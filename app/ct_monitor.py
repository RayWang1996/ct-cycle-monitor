# -*- coding: utf-8 -*-
"""CT 节拍波形监视 — 采集服务

- OPC UA 订阅采集（asyncua，只读）
- 文本日志：logs/events-YYYY-MM-DD.log（纯文本、按天轮转、保留天数可配、自动清理）
- aiohttp：静态页面 + WebSocket（load / history / events / saveConfig）

用法:
    python ct_monitor.py [--config config.json] [--host 127.0.0.1] [--port 8765]
                         [--no-browser]
"""
import argparse
import asyncio
import json
import logging
import os
import re
import shutil
import subprocess
import sys
import tempfile
import time
import webbrowser
import base64
import hashlib
import hmac
from datetime import date, datetime, timedelta
from pathlib import Path
from urllib.parse import quote

from aiohttp import WSMsgType, web

try:
    from asyncua import Client
except Exception:  # asyncua 未安装时给明确报错
    Client = None

# asyncua 内部日志在会话断开时会每秒反复打印 Publish iteration crashed traceback 等噪声；
# 连接/断开/重连已有本服务自己的日志（[站名] 已连接 / OPC UA 断开/异常），故静默 asyncua 内部日志
logging.getLogger("asyncua").setLevel(logging.CRITICAL)

if hasattr(sys.stdout, "reconfigure"):
    try:
        sys.stdout.reconfigure(encoding="utf-8")
    except Exception:
        pass

RECONCILE_SEC = 5  # 周期对账间隔（全量读当前值，兜底订阅漏通知）
OPC_WATCHDOG_SEC = 10  # asyncua 连接健康探测周期/超时：默认 1s 对慢 PLC（如 F 站 95 通道）易误判掉线 → 放宽到 10s
PBKDF2_ITER = 120000  # 管理员密码哈希迭代次数
BUILTIN_ADMIN = "王瑞祥"  # 内置管理员（写死在程序里，全权限）
ROLES = {"admin": "管理员", "engineer": "工程师", "operator": "操作员"}


def hash_password(plain: str, iterations: int = PBKDF2_ITER) -> str:
    """生成 PBKDF2-SHA256 密码哈希：pbkdf2_sha256$<迭代>$<salt_b64>$<hash_b64>"""
    salt = os.urandom(16)
    dk = hashlib.pbkdf2_hmac("sha256", plain.encode("utf-8"), salt, iterations, dklen=32)
    return "pbkdf2_sha256${}${}${}".format(
        iterations,
        base64.b64encode(salt).decode("ascii"),
        base64.b64encode(dk).decode("ascii"),
    )


def verify_password(plain: str, stored: str) -> bool:
    try:
        algo, iters, salt_b64, hash_b64 = str(stored).split("$")
        if algo != "pbkdf2_sha256":
            return False
        salt = base64.b64decode(salt_b64)
        expected = base64.b64decode(hash_b64)
        dk = hashlib.pbkdf2_hmac("sha256", str(plain).encode("utf-8"), salt, int(iters), dklen=len(expected))
        return hmac.compare_digest(dk, expected)
    except Exception:
        return False


# ----------------------------------------------------------------------------
# 基础工具
# ----------------------------------------------------------------------------
def base_dir() -> Path:
    """程序目录（PyInstaller 打包后为 exe 所在目录）。"""
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent


def open_app_window(url: str):
    """以 Edge/Chrome 的 --app 模式打开监控窗口（无地址栏/标签栏的独立窗口，
    页面可用 window.close() 自行关闭——终端关闭后自动关窗）；找不到浏览器则退回默认浏览器。"""
    candidates = []
    for env in ("PROGRAMFILES(X86)", "PROGRAMFILES", "LOCALAPPDATA"):
        base = os.environ.get(env)
        if not base:
            continue
        candidates.append(os.path.join(base, "Microsoft", "Edge", "Application", "msedge.exe"))
        candidates.append(os.path.join(base, "Google", "Chrome", "Application", "chrome.exe"))
    exe = next((c for c in candidates if os.path.exists(c)), None)
    if not exe:
        exe = shutil.which("msedge") or shutil.which("chrome")
    if exe:
        profile = Path(tempfile.gettempdir()) / "ct_monitor_browser"
        try:
            subprocess.Popen(
                [exe, f"--app={url}", f"--user-data-dir={profile}",
                 "--no-first-run", "--no-default-browser-check", "--window-size=1500,900"],
                stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
            )
            return
        except Exception as e:
            log(f"以应用窗口打开浏览器失败，改用默认浏览器: {e}")
    try:
        webbrowser.open(url)
    except Exception:
        pass


def station_specs(cfg: dict) -> list:
    """需要采集的“站”列表：普通站点 + runtime（运行时长统计信号）伪站。
    runtime 是顶层独立配置（不与站点通道混放）：{id, station, ip, var, member,
    varSet?, invert?}"""
    specs = list(cfg.get("stations", []))
    rt = cfg.get("runtime")
    if isinstance(rt, dict) and rt.get("ip") and rt.get("var") and rt.get("member"):
        specs.append({
            "name": "runtime",
            "ip": rt.get("ip"),
            "channels": [{
                "id": rt.get("id") or "runtime",
                "var": rt.get("var"),
                "varSet": rt.get("varSet") or "",
                "member": rt.get("member"),
                "type": "worktime",
                "invert": bool(rt.get("invert")),
                "cond": rt.get("cond") if isinstance(rt.get("cond"), dict) else None,
            }],
        })
    return specs


def repair(s: str) -> str:
    """汇川 PLC 把 GBK 字节塞进 OPC UA 字符串，asyncua 下表现为代理字符。"""
    if any(0xDC80 <= ord(ch) <= 0xDCFF for ch in s):
        try:
            return s.encode("utf-8", "surrogateescape").decode("gbk", "replace")
        except Exception:
            pass
    return s


async def bname(node) -> str:
    try:
        return repair((await node.read_browse_name()).Name)
    except Exception:
        return ""


COND_OPS = ("eq", "ne", "gt", "ge", "lt", "le")
COND_OPS_STR = ("eq", "ne")
OP_LABELS = {"eq": "=", "ne": "≠", "gt": ">", "ge": "≥", "lt": "<", "le": "≤"}
ALARM_VAR_RE = re.compile(r"^gLv\d+St\d+_", re.IGNORECASE)
BUILTIN_DTYPE = {
    1: "Boolean", 2: "SByte", 3: "Byte", 4: "Int16", 5: "UInt16", 6: "Int32", 7: "UInt32",
    8: "Int64", 9: "UInt64", 10: "Float", 11: "Double", 12: "String", 13: "DateTime",
    14: "Guid", 15: "ByteString", 16: "XmlElement", 17: "NodeId", 18: "ExpandedNodeId",
    19: "StatusCode", 20: "QualifiedName", 21: "LocalizedText", 22: "ExtensionObject",
    23: "DataValue", 24: "Variant", 25: "DiagnosticInfo",
}


def check_cond(cond) -> str:
    """校验判定条件 cond {op, value}；合法返回 ""，否则返回错误信息。"""
    if not isinstance(cond, dict):
        return "cond 必须是对象"
    op = str(cond.get("op") or "").lower()
    v = cond.get("value")
    if isinstance(v, str):
        if op not in COND_OPS_STR:
            return "字符串变量只支持 = / ≠"
    else:
        if isinstance(v, bool) or not isinstance(v, (int, float)):
            return "cond.value 需为数字或字符串"
        if op not in COND_OPS:
            return f"不支持的比较运算符: {op}"
    return ""


def norm_cond(ch) -> list | None:
    """判定条件规范化（用于订阅签名比较 / 传参）：无 cond 返回 None。"""
    c = ch.get("cond") if isinstance(ch, dict) else None
    if not isinstance(c, dict):
        return None
    return [str(c.get("op") or "eq").lower(), c.get("value")]


def to_logical(ch: dict, raw) -> int:
    """原始值 → 逻辑电平。
    - 有 cond {op, value}：按比较条件求值（字符串 =/≠；数值 =/≠/>/≥/</≤），成立→1；
    - 否则按 BOOL 极性：invert=True 时取反（变量 OFF 时逻辑 TRUE）。"""
    cond = ch.get("cond")
    if isinstance(cond, dict):
        op = str(cond.get("op") or "eq").lower()
        target = cond.get("value")
        if isinstance(target, str) or isinstance(raw, str):
            a = "" if raw is None else str(raw)
            b = "" if target is None else str(target)
            if op == "ne":
                return 0 if a == b else 1
            return 1 if a == b else 0
        try:
            a = float(raw)
            b = float(target)
        except (TypeError, ValueError):
            return 0
        if op == "eq":
            ok = a == b
        elif op == "ne":
            ok = a != b
        elif op == "gt":
            ok = a > b
        elif op == "ge":
            ok = a >= b
        elif op == "lt":
            ok = a < b
        elif op == "le":
            ok = a <= b
        else:
            ok = False
        return 1 if ok else 0
    v = 1 if raw else 0
    return (1 - v) if ch.get("invert") else v


async def find_plc_name(client):
    """DeviceSet 下第一个设备名（各站不同）。"""
    for ch_node in await client.get_node("i=85").get_children():
        if await bname(ch_node) == "DeviceSet":
            for p in await ch_node.get_children():
                return await bname(p)
    return None


def node_ident(node) -> str:
    """NodeId 字符串标识符部分（如 |var|PLC.Application.GVL.xxx）。"""
    try:
        s = node.nodeid.to_string()
    except Exception:
        return ""
    i = s.find(";s=")
    return s[i + 3:] if i >= 0 else ""


def is_var_node(node) -> bool:
    """只保留 |var| 变量节点（排除 |vprop| 的 Dimensions 等属性噪声节点）。"""
    return node_ident(node).startswith("|var|")


def array_suffix(node, raw_name: str) -> str:
    """数组元素 NodeId 尾部下标：...HMI_BTN[0] → "[0]"；非数组返回 ""。"""
    ident = node_ident(node)
    tail = ident.rsplit(".", 1)[-1]
    if raw_name and tail.startswith(raw_name):
        suf = tail[len(raw_name):]
        if re.fullmatch(r"(\[\d+(,\d+)*\])+", suf):
            return suf
    return ""


async def node_entry(node):
    """(显示名, 节点)；非 |var| 节点返回 None。显示名 = 浏览名 + 数组下标（如 HMI_BTN[0]）。"""
    try:
        raw = (await node.read_browse_name()).Name
    except Exception:
        return None
    if not raw or not is_var_node(node):
        return None
    name = repair(raw)
    if not name:
        return None
    return name + array_suffix(node, raw), node


async def child_nodes(node) -> dict:
    """{显示名: 子节点}（只含 |var| 节点；数组元素用显示名 HMI_BTN[0] 区分同名兄弟）。"""
    m = {}
    for k in await node.get_children():
        ent = await node_entry(k)
        if ent:
            m[ent[0]] = ent[1]
    return m


async def list_children(node) -> dict:
    """变量树一层子节点：{"children": [显示名...], "nodes": [{name, hasKids}...]}（只含 |var| 节点）。"""
    children, nodes = [], []
    for k in await node.get_children():
        ent = await node_entry(k)
        if not ent:
            continue
        nm, nd = ent
        children.append(nm)
        nodes.append({"name": nm, "hasKids": bool(await child_nodes(nd))})
    return {"children": children, "nodes": nodes}


async def resolve_set_node(client, plc: str, set_name: str):
    """按名字取 GlobalVars 下某 GVL（变量集）节点；GVL 可回退直接构造（ASCII 名）。"""
    sets = await browse_sets(client, plc)
    node = sets.get(set_name)
    if node is None and set_name == "GVL":
        node = client.get_node(f"ns=4;s=|var|{plc}.Application.GVL")
    return node


async def walk_children_by_index(node, path):
    """按过滤后的 |var| 子节点序号逐级下钻；返回 (节点, 路径显示名列表)；越界抛 ValueError。"""
    names = []
    for i, step in enumerate(path):
        items = []
        for k in await node.get_children():
            ent = await node_entry(k)
            if ent:
                items.append(ent)
        if not isinstance(step, int) or step < 0 or step >= len(items):
            raise ValueError(f"节点不存在: {path[:i + 1]}")
        nm, node = items[step]
        names.append(nm)
    return node, names


async def read_val_type(client, node) -> tuple:
    """读节点当前值并分类：返回 (valType, value, dtype)。valType ∈ bool/number/string/other。"""
    val = None
    try:
        dv = await node.read_data_value(raise_on_bad_status=False)
        if dv.Value is not None and dv.StatusCode.value == 0:
            val = dv.Value.Value
    except Exception:
        val = None
    if isinstance(val, bool):
        vtype = "bool"
    elif isinstance(val, (int, float)):
        vtype = "number"
    elif isinstance(val, str):
        vtype = "string"
        if len(val) > 80:
            val = val[:80]
    else:
        vtype = "other"
        val = None
    dtype = ""
    try:
        dt = await node.read_data_type()
        if getattr(dt, "NamespaceIndex", None) == 0 and getattr(dt, "Identifier", None) in BUILTIN_DTYPE:
            dtype = BUILTIN_DTYPE[dt.Identifier]
        else:
            tnode = client.get_node(dt)
            dtype = await bname(tnode)
    except Exception:
        pass
    return vtype, val, dtype


async def resolve_member(varnode, member: str):
    """按点分路径逐级找成员（如 Station.mode.Auto、HMI_BTN[0]）；找不到返回 None。"""
    node = varnode
    for seg in [x for x in member.split(".") if x]:
        kids = await child_nodes(node)
        node = kids.get(seg)
        if node is None:
            return None
    return node


async def find_global_vars(client, plc: str):
    """|var|{plc}.Application 下的 GlobalVars 节点（各 GVL 的容器）；找不到返回 None。"""
    try:
        app_node = client.get_node(f"ns=4;s=|var|{plc}.Application")
        for sn in await app_node.get_children():
            if await bname(sn) == "GlobalVars":
                return sn
    except Exception:
        pass
    return None


async def browse_sets(client, plc: str) -> dict:
    """变量集 = Application.GlobalVars 下的 GVL 节点（|var| 子节点）：{GVL名: 节点}。
    GlobalVars 不可浏览/为空返回 {}（调用方决定是否回退 GVL 老路径）。"""
    sets = {}
    gv = await find_global_vars(client, plc)
    if gv is None:
        return sets
    try:
        for sn in await gv.get_children():
            ent = await node_entry(sn)
            if ent:
                sets[ent[0]] = ent[1]
    except Exception:
        pass
    return sets


def client_alive(client) -> bool:
    """asyncua Client 底层连接是否仍为已连接状态（CONNECTED）。
    用于周期对账时发现会话被断开（如 PLC 会话数限制/网络断开）→ 抛异常触发整站重连，
    否则连接永久失效（订阅 publish 循环反复报错、读值全失败却被吞掉）。"""
    try:
        st = getattr(getattr(client, "uaclient", None), "state", None)
        if st is None:
            return True
        return str(getattr(st, "name", "")).upper() in ("CONNECTED", "RECONNECTING", "CONNECTING")
    except Exception:
        return True


def now_ms() -> int:
    return int(time.time() * 1000)


def log(msg: str):
    print(f"[{datetime.now():%H:%M:%S}] {msg}", flush=True)


# ----------------------------------------------------------------------------
# 文本日志
# ----------------------------------------------------------------------------
class LogStore:
    RE_FILE = re.compile(r"^events-(\d{4})-(\d{2})-(\d{2})\.log$")
    RE_BASELINE = re.compile(r"^#\s*baseline\s+(\S+)\s+([01])\s*$")

    def __init__(self, log_dir: Path, retention_days: int, baseline_provider):
        self.dir = log_dir
        self.dir.mkdir(parents=True, exist_ok=True)
        self.retention_days = max(1, int(retention_days))
        self.baseline_provider = baseline_provider  # callable -> dict[ch_id, 0|1]
        self._fh = None
        self._date = None
        self._baseline_written = False
        self.cleanup()

    def cleanup(self, now: datetime | None = None):
        """只删除本目录下 events-YYYY-MM-DD.log 且日期早于保留窗口的文件。"""
        now = now or datetime.now()
        cutoff = now.date() - timedelta(days=self.retention_days - 1)
        for f in self.dir.glob("events-*.log"):
            m = self.RE_FILE.match(f.name)
            if not m:
                continue
            try:
                d = date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
            except ValueError:
                continue
            if d < cutoff:
                try:
                    f.unlink()
                    log(f"清理过期日志: {f.name}")
                except OSError as e:
                    log(f"清理失败 {f.name}: {e}")

    def _open_day(self, d: date, baseline=None):
        if self._fh:
            try:
                self._fh.close()
            except Exception:
                pass
        path = self.dir / f"events-{d.isoformat()}.log"
        is_new = not path.exists()
        self._fh = open(path, "a", encoding="utf-8", newline="\n")
        self._date = d
        self._baseline_written = True  # 每个按天文件只写一次 baseline（新文件写头部，已有文件不再追加）
        if is_new:
            self._fh.write(f"# CT Monitor log {datetime.now():%Y-%m-%d %H:%M:%S}\n")
            self._write_baseline_lines(baseline)

    def _write_baseline_lines(self, base=None):
        if base is None:
            try:
                base = self.baseline_provider() or {}
            except Exception:
                base = {}
        for ch, v in base.items():
            self._fh.write(f"# baseline {ch} {int(bool(v))}\n")
        if base:
            self._fh.flush()

    def write_baseline_snapshot(self):
        # 只在当前文件尚未写过 baseline 时写一次；站点重连/启动不再重复追加全量快照（防日志被 baseline 撑爆）
        if self._fh and not self._baseline_written:
            self._write_baseline_lines()
            self._baseline_written = True

    def write_event(self, ts: datetime, ch: str, val: int, baseline=None):
        """baseline: 新文件第一次写事件时，用"事件发生前"的状态写 # baseline 注释
        （不能用事件发生后的状态，否则会丢掉首事件对应的初始电平）。"""
        d = ts.date()
        if self._date != d:
            old = self._date
            self._open_day(d, baseline)
            if old is not None and old != d:
                self.cleanup(ts)
        self._fh.write(
            f"{ts:%Y-%m-%d %H:%M:%S}.{ts.microsecond // 1000:03d} {ch} {int(bool(val))}\n"
        )
        self._fh.flush()

    def _sorted_files(self):
        files = []
        for f in self.dir.glob("events-*.log"):
            m = self.RE_FILE.match(f.name)
            if not m:
                continue
            try:
                d = date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
            except ValueError:
                continue
            files.append((d, f))
        files.sort(key=lambda x: x[0])
        return [f for _, f in files]

    @staticmethod
    def _parse_ts(date_s: str, time_s: str):
        """日志时间戳 "YYYY-MM-DD" + "HH:MM:SS.mmm" → 毫秒时间戳；解析失败返回 None。"""
        try:
            return int(datetime.fromisoformat(date_s + " " + time_s).timestamp() * 1000)
        except (ValueError, OverflowError, OSError):
            return None

    def last_event_states_with_ts(self) -> dict:
        """每个通道最后一条事件 (值, 时间戳ms)。仅回放事件行（不含 baseline 注释），一次遍历完成。"""
        out: dict = {}
        for f in self._sorted_files():
            try:
                with open(f, "r", encoding="utf-8", errors="replace") as fh:
                    for line in fh:
                        if not line or line.startswith("#"):
                            continue
                        parts = line.split()
                        if len(parts) >= 4:
                            ms = self._parse_ts(parts[0], parts[1])
                            out[parts[2]] = (1 if parts[3] in ("1", "true", "True") else 0, ms or 0)
            except OSError:
                pass
        return out

    def last_event_states(self) -> dict:
        """只回放事件行，得到每个通道最后一条事件的值。

        页面显示状态由事件流推导，重启后对账必须以"最后事件值"为基准（不能含 baseline 注释，
        否则重启时把实际值对齐到了 baseline 就不会补发事件，页面仍停在旧事件状态）。"""
        return {k: v[0] for k, v in self.last_event_states_with_ts().items()}

    def last_event_states_ts(self) -> dict:
        """每个通道最后一条事件 (值, 时间戳ms)。仅回放事件行（不含 baseline 注释）。"""
        return {k: v[1] for k, v in self.last_event_states_with_ts().items()}

    def load_since(self, since_ms: int):
        """按日期顺序读日志。

        返回 (events, baseline):
          events   : [[ts_ms, ch, val], ...]  (仅 ts >= since_ms)
          baseline : {ch: val}  最早出现的 baseline（= 最早事件的初始状态）
        """
        events = []
        baseline: dict[str, int] = {}
        base_seen: set[str] = set()
        for f in self._sorted_files():
            try:
                with open(f, "r", encoding="utf-8", errors="replace") as fh:
                    for line in fh:
                        line = line.rstrip("\r\n")
                        if not line:
                            continue
                        if line.startswith("#"):
                            m = self.RE_BASELINE.match(line)
                            if m and m.group(1) not in base_seen:
                                base_seen.add(m.group(1))
                                baseline[m.group(1)] = int(m.group(2))
                            continue
                        parts = line.split()
                        if len(parts) < 4:
                            continue
                        ts = self._parse_ts(parts[0], parts[1])
                        if ts is None:
                            continue
                        if ts >= since_ms:
                            events.append([ts, parts[2], 1 if parts[3] in ("1", "true", "True") else 0])
            except OSError as e:
                log(f"读取日志失败 {f.name}: {e}")
        return events, baseline


# ----------------------------------------------------------------------------
# 记录器（状态 + 消抖 + 落日志 + 推送）
# ----------------------------------------------------------------------------
class Recorder:
    def __init__(self, logstore: LogStore, hub: "Hub", debounce_ms: int):
        self.log = logstore
        self.hub = hub
        self.debounce_ms = max(0, int(debounce_ms))
        # 用"日志里最后一条事件的值"做种子：重启后若实际值不同，set_initial() 会补发边沿事件，
        # 保证页面状态（由事件推导）与 PLC 实际值一致
        # 每个通道当前状态的起始时间（ms）：最后一条事件的时间；启动时基线读到的静默初值 = 读到时刻
        try:
            last = logstore.last_event_states_with_ts()
        except Exception:
            last = {}
        self.states: dict[str, int] = {k: v[0] for k, v in last.items()}
        self.state_ts: dict[str, int] = {k: v[1] for k, v in last.items()}
        self._pending: dict[str, asyncio.Task] = {}

    def baseline(self) -> dict[str, int]:
        return dict(self.states)

    def _cancel_pending(self, ch: str):
        t = self._pending.pop(ch, None)
        if t:
            t.cancel()

    def set_initial(self, ch: str, val: int):
        """初始化/重连/对账时的当前实际值（不产生事件；若与旧状态不同则补记事件）。
        以实际读值为准：先取消该通道尚未落盘的消抖任务，避免旧值随后覆盖对账结果。"""
        val = 1 if val else 0
        self._cancel_pending(ch)
        if ch not in self.states:
            self.states[ch] = val
            self.state_ts[ch] = now_ms()
            return
        if self.states[ch] != val:
            self._commit(ch, val)

    def on_raw_change(self, ch: str, val: int):
        val = 1 if val else 0
        cur = self.states.get(ch)
        if cur is None:
            self.states[ch] = val
            self.state_ts[ch] = now_ms()
            return
        if val == cur:
            # 回弹（bounce back）：取消尚未落盘的变化
            self._cancel_pending(ch)
            return
        if self.debounce_ms <= 0:
            self._commit(ch, val)
            return
        self._cancel_pending(ch)
        self._pending[ch] = asyncio.create_task(self._commit_later(ch, val))

    async def _commit_later(self, ch: str, val: int):
        try:
            await asyncio.sleep(self.debounce_ms / 1000.0)
        except asyncio.CancelledError:
            return
        if self._pending.get(ch) is asyncio.current_task():
            self._pending.pop(ch, None)
        if self.states.get(ch) != val:
            self._commit(ch, val)

    def _commit(self, ch: str, val: int):
        pre = dict(self.states)  # 事件发生前的状态：新文件 baseline 要记录它
        self.states[ch] = val
        ts = datetime.now()
        ts_ms = int(ts.timestamp() * 1000)
        self.state_ts[ch] = ts_ms
        self.log.write_event(ts, ch, val, baseline=pre)
        self.hub.push_events([[ts_ms, ch, val]])


# ----------------------------------------------------------------------------
# OPC UA 采集
# ----------------------------------------------------------------------------
class SubHandler:
    """单站订阅回调：node_map 必须是该站自己的 {nodeid_key: (channel_id, 判定配置)}。

    注意：不同 PLC 的 NodeId 字符串可能完全相同（PLC 名都是 Inovance-ARM-Linux、
    GVL 变量同名，如多站的 CyFB_st1托盘顶升气缸），不能共用一个全局映射表，
    否则后注册的站会覆盖先注册的站，通知被路由到错误站点（2026-12-15 大坑）。
    判定配置 = 通道配置字典（含 invert / cond），入队前经 to_logical 换算为逻辑 0/1
    （兼容旧写法：直接传 bool 表示 invert）。
    """
    def __init__(self, node_map: dict, queue: asyncio.Queue):
        self.node_map = node_map
        self.queue = queue

    def datachange_notification(self, node, val, data_value):
        try:
            key = repair(node.nodeid.to_string())
            ent = self.node_map.get(key)
            if ent:
                ch, cfg = ent
                if not isinstance(cfg, dict):
                    cfg = {"invert": bool(cfg)}
                self.queue.put_nowait((ch, to_logical(cfg, val)))
        except Exception:
            pass

    def status_change_notification(self, status):
        """asyncua 订阅状态变化回调（缺省会被 asyncua 打日志提示；这里忽略）。"""
        pass


class OpcCollector:
    def __init__(self, cfg: dict, recorder: Recorder):
        self.cfg = cfg
        self.recorder = recorder
        self.queue: asyncio.Queue = asyncio.Queue()
        self._tasks: list[asyncio.Task] = []
        self._consumer: asyncio.Task | None = None
        # 站名 → 当前在线 asyncua Client（供报警自动探测复用同一会话，避免新建会话挤掉采集连接）
        self.live_clients: dict = {}

    async def _broadcast_current(self, channels: list):
        """把指定通道的当前逻辑状态推给所有页面（WS 消息 current）。
        用于站点连接/重连读完基线后主动对齐页面状态（页面早于 PLC 连接打开时兜底）。"""
        states = {}
        for c in channels:
            cid = c.get("id")
            if cid and cid in self.recorder.states:
                states[cid] = self.recorder.states[cid]
        if not states:
            return
        since = {cid: self.recorder.state_ts.get(cid, 0) for cid in states}
        payload = json.dumps({"type": "current", "serverTime": now_ms(), "states": states, "since": since},
                             ensure_ascii=False, separators=(",", ":"))
        try:
            await self.recorder.hub.broadcast(payload)
        except Exception:
            pass

    # ---- 生命周期 ----
    async def start(self):
        self._consumer = asyncio.create_task(self._consume())
        self._start_stations()

    def _start_stations(self):
        for st in station_specs(self.cfg):
            self._tasks.append(asyncio.create_task(self._station_loop(st)))
            log(f"站点任务启动: {st.get('name')} ({st.get('ip')})")

    async def stop(self):
        for t in self._tasks:
            t.cancel()
        for t in self._tasks:
            try:
                await t
            except (asyncio.CancelledError, Exception):
                pass
        self._tasks.clear()
        self.live_clients.clear()
        if self._consumer:
            self._consumer.cancel()
            try:
                await self._consumer
            except (asyncio.CancelledError, Exception):
                pass
            self._consumer = None

    async def apply_config(self, cfg: dict):
        await self.stop()
        self.cfg = cfg
        await self.start()

    # ---- 事件消费 ----
    async def _consume(self):
        while True:
            ch, val = await self.queue.get()
            try:
                self.recorder.on_raw_change(ch, val)
            except Exception as e:
                log(f"处理事件失败 {ch}: {e}")

    # ---- 单站：连接 → 解析节点 → 基线 → 订阅 ----
    async def _station_loop(self, station: dict):
        name = station.get("name", "?")
        ip = station.get("ip")
        while True:
            try:
                await self._run_station(station)
                self.live_clients.pop(name, None)
                await asyncio.sleep(3)  # 订阅正常结束（很少见）→ 重连
            except asyncio.CancelledError:
                self.live_clients.pop(name, None)
                raise
            except Exception as e:
                self.live_clients.pop(name, None)
                log(f"[{name}] OPC UA 断开/异常: {type(e).__name__}: {str(e)[:120]}，5 秒后重连")
                await asyncio.sleep(5)

    async def _run_station(self, station: dict):
        if Client is None:
            raise RuntimeError("asyncua 未安装")
        name = station.get("name", "?")
        ip = station.get("ip")
        port = int(self.cfg.get("opcua", {}).get("port", 4840))
        publish_ms = int(self.cfg.get("opcua", {}).get("publishingIntervalMs", 100))
        url = f"opc.tcp://{ip}:{port}"
        channels = [c for c in station.get("channels", []) if c.get("var")]

        async with Client(url, timeout=10, watchdog_intervall=OPC_WATCHDOG_SEC) as client:
            # 1) 动态取 PLC 名（各站不同）
            plc = await find_plc_name(client)
            if not plc:
                raise RuntimeError("未找到 DeviceSet/PLC 名")
            self.live_clients[name] = client  # 已连接会话登记（报警自动探测可复用，避免新开会话挤掉采集）

            # 2) 浏览 Application 下的变量集（默认 GVL），按名字逐级解析节点
            #    （中文 NodeId 是 GBK 字节，不能手拼 NodeId：只能浏览节点再按名字匹配）
            set_nodes = await browse_sets(client, plc)
            if not set_nodes:
                # 兜底：Application 不可浏览时沿用 GVL 老路径（ASCII 名，可安全构造）
                set_nodes = {"GVL": client.get_node(f"ns=4;s=|var|{plc}.Application.GVL")}
            set_var_maps = {}  # 变量集名 → {变量名: node}（按需加载）

            resolved = []  # (channel_cfg, node)
            local_map: dict[str, tuple] = {}  # 本站专属 nodeid_key → (channel_id, channel_cfg)（不能跨站共用）
            for c in channels:
                set_name = (c.get("varSet") or "GVL").strip() or "GVL"
                if set_name not in set_var_maps:
                    snode = set_nodes.get(set_name)
                    if snode is None and set_name == "GVL":
                        snode = client.get_node(f"ns=4;s=|var|{plc}.Application.GVL")
                    set_var_maps[set_name] = (await child_nodes(snode)) if snode is not None else None
                varmap = set_var_maps[set_name]
                if varmap is None:
                    log(f"[{name}] 找不到变量集: {set_name}")
                    continue
                varnode = varmap.get(c["var"])
                if varnode is None:
                    log(f"[{name}] 找不到变量: {set_name}.{c['var']}")
                    continue
                member = (c.get("member") or "").strip()
                if not member:
                    # 独立布尔变量（如报警 gLv*St*_xxx）：变量节点本身就是信号
                    node = varnode
                else:
                    # 成员支持点分路径（如 Station.mode.Auto、HMI_BTN[0]），逐级解析
                    node = await resolve_member(varnode, member)
                    if node is None:
                        log(f"[{name}] {set_name}.{c['var']} 找不到成员: {member}")
                        continue
                key = repair(node.nodeid.to_string())
                local_map[key] = (c["id"], c)
                resolved.append((c, node))

            if not resolved:
                raise RuntimeError("没有可订阅的通道")

            # 3) 基线读取（重连时与旧状态不同的会补记事件）
            for c, node in resolved:
                try:
                    dv = await node.read_data_value(raise_on_bad_status=False)
                    if dv.Value is not None and dv.Value.Value is not None and dv.StatusCode.value == 0:
                        self.recorder.set_initial(c["id"], to_logical(c, dv.Value.Value))
                except Exception as e:
                    log(f"[{name}] 读取基线失败 {c['id']}: {str(e)[:80]}")
            self.recorder.log.write_baseline_snapshot()

            # 4) 订阅（每站独立 SubHandler + 独立映射，避免同名 NodeId 串站）
            handler = SubHandler(local_map, self.queue)
            sub = await client.create_subscription(publish_ms, handler)
            for c, node in resolved:
                await sub.subscribe_data_change(node)
            log(f"[{name}] 已连接 plc={plc}，订阅 {len(resolved)} 个通道")
            # 基线读取完成后把本站各通道当前逻辑状态推给所有已打开页面：
            # 页面可能早于 PLC 连接打开（当时 current 为空/旧），否则首次启动会一直停在等待/旧状态
            await self._broadcast_current([c for c, _ in resolved])

            # 5) 保持连接 + 周期对账（每 5 秒全量读当前值，与记录状态比对：
            #    订阅若漏了通知，会在下一次对账时补发事件，确保页面状态与实际一致）
            #    每秒顺带检查底层连接状态：会话被 PLC 断开时抛异常 → 整站重建连接（否则 publish 循环空转报错）
            slept = 0.0
            chunk = min(max(RECONCILE_SEC, 0.05), 1.0)
            while True:
                await asyncio.sleep(chunk)
                slept += chunk
                if not client_alive(client):
                    raise ConnectionError("OPC UA 会话已断开")
                if slept < RECONCILE_SEC:
                    continue
                slept = 0.0
                vals = await asyncio.gather(*[self._read_val(node) for _, node in resolved])
                for (c, _), val in zip(resolved, vals):
                    if val is not None:
                        self.recorder.set_initial(c["id"], to_logical(c, val))

    @staticmethod
    async def _read_val(node):
        # 单节点临时读取失败（超时/状态码异常）返回 None，不能让它中断对账循环导致整站重连
        try:
            dv = await node.read_data_value(raise_on_bad_status=False)
            if dv.Value is not None and dv.Value.Value is not None and dv.StatusCode.value == 0:
                return dv.Value.Value  # 原始值（BOOL/数值/字符串原样返回，交给 to_logical 判定）
        except Exception:
            pass
        return None


# ----------------------------------------------------------------------------
# WebSocket 推送中心
# ----------------------------------------------------------------------------
class Hub:
    def __init__(self):
        self.clients: dict[web.WebSocketResponse, asyncio.Lock] = {}
        self._pending: list = []
        self._wake = asyncio.Event()

    def add(self, ws: web.WebSocketResponse):
        self.clients[ws] = asyncio.Lock()

    def remove(self, ws: web.WebSocketResponse):
        self.clients.pop(ws, None)

    def push_events(self, events: list):
        if events:
            self._pending.extend(events)
            self._wake.set()

    async def send(self, ws: web.WebSocketResponse, payload: str):
        lock = self.clients.get(ws)
        if lock is None:
            return
        async with lock:
            try:
                await ws.send_str(payload)
            except Exception:
                self.remove(ws)

    async def broadcast(self, payload: str):
        wss = list(self.clients.keys())
        if wss:
            # 并行发送：单个慢客户端不拖累其他页面（send 内部已捕获异常并移除断开连接）
            await asyncio.gather(*(self.send(ws, payload) for ws in wss))

    async def flush_loop(self):
        while True:
            await self._wake.wait()
            await asyncio.sleep(0.1)  # 批量节拍 ~100ms
            self._wake.clear()
            if not self._pending or not self.clients:
                self._pending.clear()
                continue
            batch = self._pending
            self._pending = []
            payload = json.dumps({"type": "events", "events": batch},
                                 ensure_ascii=False, separators=(",", ":"))
            await self.broadcast(payload)


# ----------------------------------------------------------------------------
# HTTP / WebSocket 应用
# ----------------------------------------------------------------------------
class App:
    def __init__(self, cfg_path: Path, args):
        self.cfg_path = cfg_path
        self.args = args
        self.authed: dict = {}  # ws -> 登录会话 {username, role, is_boss}
        self.browse_cache: dict = {}  # ip -> (timestamp, payload) 变量树缓存
        self._ensure_config_file()  # 打包后首次运行：没有 config.json 就从内置模板生成
        self.cfg = self._load_cfg()
        self._normalize_auth()  # 明文密码自动迁移为 PBKDF2 哈希
        self.app_dir = base_dir()
        self.html_path = self.app_dir / "ct-wave.html"
        if not self.html_path.exists():
            cand = Path(getattr(sys, "_MEIPASS", "")) / "ct-wave.html" if getattr(sys, "frozen", False) else None
            if cand and cand.exists():
                self.html_path = cand
            elif (Path(__file__).resolve().parent / "ct-wave.html").exists():
                self.html_path = Path(__file__).resolve().parent / "ct-wave.html"
        self.hub = Hub()
        self.log = LogStore(self.app_dir / "logs",
                            self.cfg.get("logging", {}).get("retentionDays", 2),
                            lambda: self.recorder.baseline() if hasattr(self, "recorder") else {})
        self.recorder = Recorder(self.log, self.hub,
                                 self.cfg.get("logging", {}).get("debounceMs", 20))
        self.source = None

    def _load_cfg(self) -> dict:
        if not self.cfg_path.exists():
            raise FileNotFoundError(f"找不到配置文件: {self.cfg_path}")
        with open(self.cfg_path, "r", encoding="utf-8") as f:
            return json.load(f)

    def _ensure_config_file(self):
        """config.json 不存在时（如 exe 首次运行）从 config.default.json 模板生成。"""
        if self.cfg_path.exists():
            return
        candidates = [base_dir() / "config.default.json",
                      Path(__file__).resolve().parent / "config.default.json"]
        if getattr(sys, "frozen", False):
            candidates.append(Path(getattr(sys, "_MEIPASS", "")) / "config.default.json")
        tmpl = next((p for p in candidates if p.exists()), None)
        self.cfg_path.parent.mkdir(parents=True, exist_ok=True)
        if tmpl is not None:
            self.cfg_path.write_text(tmpl.read_text(encoding="utf-8"), encoding="utf-8")
            log(f"未找到配置，已从内置模板生成: {self.cfg_path}")
        else:
            default_cfg = {
                "logging": {"retentionDays": 2, "debounceMs": 20},
                "stats": {"minCycleSec": 2},
                "auth": {"username": "王瑞祥"},
                "web": {"host": "127.0.0.1", "port": 8765},
                "opcua": {"port": 4840, "publishingIntervalMs": 100},
                "stations": [],
            }
            with open(self.cfg_path, "w", encoding="utf-8") as f:
                json.dump(default_cfg, f, ensure_ascii=False, indent=2)
                f.write("\n")
            log(f"未找到配置和模板，已生成最小默认配置: {self.cfg_path}")

    def _normalize_auth(self):
        """auth = {"username":"王瑞祥","passwordHash":内置管理员哈希,"users":[{username,role,passwordHash}...]}
        兼容旧配置：明文 password 自动迁移；补齐 users 列表。"""
        auth = self.cfg.get("auth")
        changed = False
        if not isinstance(auth, dict) or not auth.get("username"):
            auth = {"username": BUILTIN_ADMIN}
            self.cfg["auth"] = auth
            changed = True
        if auth.get("password"):  # 旧版明文密码 → 哈希
            plain = str(auth.pop("password"))
            auth["passwordHash"] = hash_password(plain)
            changed = True
            log("管理员密码已从明文迁移为 PBKDF2 哈希存储")
        if not auth.get("passwordHash"):
            auth["passwordHash"] = hash_password("1996")
            changed = True
            log("已生成默认管理员密码哈希，账号密码请联系王瑞祥")
        if auth.get("username") != BUILTIN_ADMIN:
            auth["username"] = BUILTIN_ADMIN  # 内置管理员固定为 王瑞祥
            changed = True
        users = auth.get("users")
        if not isinstance(users, list):
            users = []
            auth["users"] = users
            changed = True
        clean_users = []
        for u in users:
            if not isinstance(u, dict):
                continue
            un = str(u.get("username") or "").strip()
            role = u.get("role") if u.get("role") in ROLES else "operator"
            ph = u.get("passwordHash")
            if not un or not ph or un == BUILTIN_ADMIN:
                continue
            clean_users.append({"username": un, "role": role, "passwordHash": str(ph)})
        if clean_users != users:
            auth["users"] = clean_users
            changed = True
        if changed:
            try:
                self._save_cfg(self.cfg)
            except Exception as e:
                log(f"保存迁移后的配置失败: {e}")

    def _save_cfg(self, cfg: dict):
        tmp = self.cfg_path.with_suffix(".json.tmp")
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump(cfg, f, ensure_ascii=False, indent=2)
            f.write("\n")
        tmp.replace(self.cfg_path)

    async def start_source(self):
        self.source = OpcCollector(self.cfg, self.recorder)
        await self.source.start()

    # ---- HTTP ----
    async def index(self, request):
        try:
            html = self.html_path.read_text(encoding="utf-8")
            return web.Response(text=html, content_type="text/html", charset="utf-8")
        except Exception as e:
            return web.Response(text=f"无法读取页面: {e}", status=500)

    async def export_report(self, request):
        """导出 Excel 统计报表（保留期全量日志）。"""
        try:
            import openpyxl  # noqa: F401
        except ImportError:
            return web.Response(
                status=501,
                text="缺少 openpyxl 依赖：开发运行请 uv run --with openpyxl ...；"
                     "打包 exe 时需把 openpyxl 一起打包。")
        try:
            import exporter
            data, filename = await asyncio.to_thread(exporter.build_report, self.cfg, self.log)
        except Exception as e:
            log(f"导出报表失败: {type(e).__name__}: {e}")
            return web.Response(status=500, text=f"导出报表失败: {e}")
        headers = {
            "Content-Type": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            "Content-Disposition": f"attachment; filename=\"ct_report.xlsx\"; filename*=UTF-8''{quote(filename)}",
        }
        log(f"导出报表: {filename} ({len(data)} bytes)")
        return web.Response(body=data, headers=headers)

    # ---- 变量树浏览（配置弹窗 ⋯ 按钮用；Application.GlobalVars 下的 GVL 变量集 → 变量 → 任意层成员，按子节点序号递归懒加载） ----
    async def _browse_with(self, ip: str, fn):
        """统一打开 OPC UA 客户端并解析 PLC 名，再交给 fn(client, plc) 执行（找不到 PLC 名返回错误）。"""
        port = int(self.cfg.get("opcua", {}).get("port", 4840))
        url = f"opc.tcp://{ip}:{port}"
        async with Client(url, timeout=8) as c:
            plc = await find_plc_name(c)
            if not plc:
                return {"ok": False, "error": "未找到 PLC 名（DeviceSet）"}
            return await fn(c, plc)

    async def _browse_top(self, ip: str) -> dict:
        if Client is None:
            return {"ok": False, "error": "asyncua 未安装"}

        async def run(c, plc):
            sets = await browse_sets(c, plc)
            if not sets:
                # 兜底：GlobalVars 不可浏览时仍提供 GVL 入口（老行为）
                return {"ok": True, "plc": plc, "items": ["GVL"]}
            return {"ok": True, "plc": plc, "items": list(sets.keys())}

        return await self._browse_with(ip, run)

    async def _browse_set_vars(self, ip: str, set_name: str) -> dict:
        if Client is None:
            return {"ok": False, "error": "asyncua 未安装"}

        async def run(c, plc):
            snode = await resolve_set_node(c, plc, set_name)
            if snode is None:
                return {"ok": False, "error": f"找不到变量集: {set_name}"}
            out = await list_children(snode)
            out["ok"] = True
            return out

        return await self._browse_with(ip, run)

    async def _browse_var_children(self, ip: str, var_name: str, set_name: str = "GVL") -> dict:
        """旧调用兼容（无 set 时默认 GVL）：按变量名取一层子节点。"""
        return await self._browse_children(ip, set_name, [var_name])

    async def _browse_children(self, ip: str, set_name: str, path: list) -> dict:
        """path = 从变量集节点起逐级子节点序号（如 [3] 变量、[3, 0, 2] 变量→成员→成员）。
        path 某一项是字符串时按显示名匹配（旧 ?var= 兼容）；整数按过滤后子节点序号取。"""
        if Client is None:
            return {"ok": False, "error": "asyncua 未安装"}

        async def run(c, plc):
            node = await resolve_set_node(c, plc, set_name)
            if node is None:
                return {"ok": False, "error": f"找不到变量集: {set_name}"}
            for i, step in enumerate(path):
                if isinstance(step, int):
                    try:
                        node, _ = await walk_children_by_index(node, [step])
                    except ValueError:
                        return {"ok": False, "error": f"节点不存在: {path[:i + 1]}"}
                else:
                    kids = await child_nodes(node)
                    node = kids.get(step)
                    if node is None:
                        return {"ok": False, "error": (f"找不到变量: {step}" if i == 0 else f"找不到成员: {step}")}
            out = await list_children(node)
            out["ok"] = True
            return out

        return await self._browse_with(ip, run)

    async def _browse_node_info(self, ip: str, set_name: str, path: list) -> dict:
        """选中变量时才读：返回该节点的类型/当前值/dtype（判定条件编辑器用）。"""
        if Client is None:
            return {"ok": False, "error": "asyncua 未安装"}

        async def run(c, plc):
            snode = await resolve_set_node(c, plc, set_name)
            if snode is None:
                return {"ok": False, "error": f"找不到变量集: {set_name}"}
            try:
                node, names = await walk_children_by_index(snode, path)
            except ValueError as e:
                return {"ok": False, "error": str(e)}
            vtype, val, dtype = await read_val_type(c, node)
            return {"ok": True, "name": names[-1] if names else "", "valType": vtype,
                    "value": val, "dtype": dtype}

        return await self._browse_with(ip, run)

    async def browse_station(self, request):
        ip = (request.query.get("ip") or "").strip()
        var = (request.query.get("var") or "").strip()
        set_name = (request.query.get("set") or "").strip()
        path_s = (request.query.get("path") or "").strip()
        node_info = (request.query.get("node") or "") == "1"
        if not ip:
            return web.json_response({"ok": False, "error": "缺少 ip"})
        path = None
        if path_s:
            try:
                path = [int(x) for x in path_s.split(".") if x != ""]
            except ValueError:
                return web.json_response({"ok": False, "error": "path 参数错误"})
        if node_info:
            if path is None:
                return web.json_response({"ok": False, "error": "缺少 path"})
            set_name = set_name or "GVL"
            key = f"{ip}|{set_name}|p:{path_s}|n"
        elif var:
            set_name = set_name or "GVL"
            key = f"{ip}|{set_name}|{var}"
        elif path is not None:
            set_name = set_name or "GVL"
            key = f"{ip}|{set_name}|p:{path_s}"
        elif set_name:
            key = f"{ip}|{set_name}"
        else:
            key = ip
        now = time.time()
        cached = self.browse_cache.get(key)
        if cached and now - cached[0] < 600:
            payload = cached[1]
        else:
            try:
                if node_info:
                    coro = self._browse_node_info(ip, set_name, path)
                elif var:
                    coro = self._browse_children(ip, set_name, [var])
                elif path is not None:
                    coro = self._browse_children(ip, set_name, path)
                elif set_name:
                    coro = self._browse_set_vars(ip, set_name)
                else:
                    coro = self._browse_top(ip)
                payload = await asyncio.wait_for(coro, timeout=40)
            except Exception as e:
                payload = {"ok": False, "error": f"{type(e).__name__}: {str(e)[:120]}"}
            if payload.get("ok"):
                self.browse_cache[key] = (now, payload)
                if node_info:
                    log(f"变量树节点信息: {key} 类型={payload.get('valType')}")
                else:
                    log(f"变量树浏览成功: {key} 数量={len(payload.get('items', payload.get('children', [])))}")
            else:
                log(f"变量树浏览失败: {key} {payload.get('error')}")
        return web.Response(
            text=json.dumps(payload, ensure_ascii=False),
            content_type="application/json", charset="utf-8")

    # ---- 自动探测报警变量（报警配置页「自动探测报警」按钮用） ----
    async def _probe_station_alarms(self, ip: str, live_client=None) -> dict:
        """只读探测一个站点：所有 GVL 变量集下名字匹配 gLv{n}St{n}_ 前缀的 BOOL 变量。
        返回 {ok, plc, alarms:[{var, varSet(GVL 为空), label, value}]}。
        live_client：采集服务当前已连接的该站 Client（可传则复用该会话，不新建连接、不挤掉采集）；失败时退回临时连接。"""
        if Client is None:
            return {"ok": False, "error": "asyncua 未安装", "alarms": []}

        async def collect(c) -> dict:
            plc = await find_plc_name(c)
            if not plc:
                return {"ok": False, "error": "未找到 PLC 名（DeviceSet）", "alarms": []}
            sets = await browse_sets(c, plc)
            if not sets:
                sets = {"GVL": c.get_node(f"ns=4;s=|var|{plc}.Application.GVL")}
            alarms = []
            seen = set()
            for sname, snode in sets.items():
                try:
                    kids = await child_nodes(snode)
                except Exception:
                    continue
                for name, node in kids.items():
                    if not ALARM_VAR_RE.match(name):
                        continue
                    key = (sname, name)
                    if key in seen:
                        continue
                    seen.add(key)
                    try:
                        vtype, val, dtype = await read_val_type(c, node)
                    except Exception:
                        continue
                    if not (vtype == "bool" or dtype == "Boolean"):
                        continue
                    label = ALARM_VAR_RE.sub("", name, 1) or name
                    alarms.append({
                        "var": name,
                        "varSet": "" if sname == "GVL" else sname,
                        "label": label,
                        "value": (True if val else False) if val is not None else None,
                    })
            alarms.sort(key=lambda a: (a["varSet"], a["var"]))
            return {"ok": True, "plc": plc, "alarms": alarms}

        if live_client is not None:
            try:
                return await collect(live_client)
            except Exception:
                pass  # 在线会话异常/正在重连 → 退回新建临时会话
        port = int(self.cfg.get("opcua", {}).get("port", 4840))
        url = f"opc.tcp://{ip}:{port}"
        async with Client(url, timeout=8, watchdog_intervall=OPC_WATCHDOG_SEC) as c:
            return await collect(c)

    async def probe_alarms(self, request):
        """POST {"stations":[{name, ip}]} → {"ok":true,"results":[{name, ip, ok, error?, alarms:[...]}]}
        只读探测各站报警变量。站点已有采集在线会话时直接复用该会话（不新建连接、不与采集抢会话）；
        其余站点临时连接（≤2 站并发）；单站超时 45s，错误按站返回，不影响其他站。"""
        try:
            body = await request.json()
        except Exception:
            return web.json_response({"ok": False, "error": "请求格式错误"}, status=400)
        stations = body.get("stations") if isinstance(body, dict) else None
        if not isinstance(stations, list) or not stations:
            return web.json_response({"ok": False, "error": "缺少 stations"})
        src = getattr(self, "source", None)
        live_map = getattr(src, "live_clients", None) if src is not None else None
        if not isinstance(live_map, dict):
            live_map = {}
        # 临时新建连接的并发限制（已有在线会话的站点复用会话，不占此名额）
        sem = asyncio.Semaphore(2)

        async def one(name: str, ip: str) -> dict:
            live = live_map.get(name)
            if live is not None:
                try:
                    r = await asyncio.wait_for(self._probe_station_alarms(ip, live_client=live), timeout=45)
                except Exception as e:
                    r = {"ok": False, "error": f"{type(e).__name__}: {str(e)[:100]}", "alarms": []}
            else:
                async with sem:
                    try:
                        r = await asyncio.wait_for(self._probe_station_alarms(ip), timeout=45)
                    except Exception as e:
                        r = {"ok": False, "error": f"{type(e).__name__}: {str(e)[:100]}", "alarms": []}
            r["name"] = name
            r["ip"] = ip
            return r

        tasks = []
        for st in stations:
            if not isinstance(st, dict):
                continue
            name = str(st.get("name") or "").strip()
            ip = str(st.get("ip") or "").strip()
            if name and ip:
                tasks.append(one(name, ip))
        results = list(await asyncio.gather(*tasks))
        total = sum(len(r.get("alarms") or []) for r in results)
        log(f"自动探测报警: {len(results)} 站，发现 {total} 个候选报警变量")
        payload = {"ok": True, "results": results}
        return web.Response(
            text=json.dumps(payload, ensure_ascii=False),
            content_type="application/json", charset="utf-8")

    # ---- WebSocket ----
    def _check_login(self, username, password):
        """校验账号密码；成功返回会话 {username, role, is_boss}，失败返回 None。"""
        username = str(username or "")
        password = str(password or "")
        auth = self.cfg.get("auth") or {}
        if username == BUILTIN_ADMIN:
            stored = auth.get("passwordHash")
            if stored and verify_password(password, str(stored)):
                return {"username": BUILTIN_ADMIN, "role": "admin", "is_boss": True}
            return None
        for u in auth.get("users") or []:
            if u.get("username") == username:
                if verify_password(password, str(u.get("passwordHash") or "")):
                    return {"username": username, "role": u.get("role", "operator"), "is_boss": False}
                return None
        return None

    async def ws_handler(self, request):
        ws = web.WebSocketResponse(heartbeat=30)
        await ws.prepare(request)
        self.hub.add(ws)
        try:
            async for msg in ws:
                if msg.type != WSMsgType.TEXT:
                    continue
                try:
                    data = json.loads(msg.data)
                except Exception:
                    continue
                t = data.get("type")
                if t == "load":
                    try:
                        since = int(data.get("sinceTs") or 0)
                    except (TypeError, ValueError):
                        since = 0
                    await self._send_initial(ws, since)
                elif t == "login":
                    session = self._check_login(data.get("username"), data.get("password"))
                    ok = session is not None
                    if ok:
                        self.authed[ws] = session
                    else:
                        self.authed.pop(ws, None)
                        await asyncio.sleep(0.5)  # 登录失败延迟，防暴力尝试
                    result = {"type": "loginResult", "ok": ok}
                    if ok:
                        result.update({"username": session["username"], "role": session["role"],
                                       "is_boss": session["is_boss"]})
                    await self.hub.send(ws, json.dumps(result, ensure_ascii=False))
                    log(f"登录{'成功' if ok else '失败'}: {data.get('username')!r}"
                        + (f" ({session['role']})" if ok else ""))
                elif t == "logout":
                    prev = self.authed.pop(ws, None)
                    if prev:
                        log(f"退出登录: {prev.get('username')!r} ({prev.get('role')})")
                    await self.hub.send(ws, '{"type":"logoutResult","ok":true}')
                elif t == "saveConfig":
                    session = self.authed.get(ws)
                    if not session:
                        await self.hub.send(ws, json.dumps(
                            {"type": "configSaved", "ok": False, "error": "未登录，请先登录"},
                            ensure_ascii=False))
                        continue
                    await self._handle_save_config(ws, data.get("config"), session)
                elif t == "userOp":
                    session = self.authed.get(ws)
                    if not session:
                        await self.hub.send(ws, json.dumps(
                            {"type": "userOpResult", "ok": False, "error": "未登录"},
                            ensure_ascii=False))
                        continue
                    await self._handle_user_op(ws, session, data)
        finally:
            self.hub.remove(ws)
            self.authed.pop(ws, None)
        return ws

    async def _send_initial(self, ws, since_ms: int):
        await self.hub.send(ws, json.dumps({"type": "config", "config": self.cfg},
                                           ensure_ascii=False, separators=(",", ":")))
        # 读日志放到线程里执行，避免大日志解析阻塞主事件循环（OPC 订阅 / 实时推送）
        events, baseline = await asyncio.to_thread(self.log.load_since, since_ms)
        chunk = 5000
        for i in range(0, len(events), chunk):
            payload = json.dumps({"type": "history", "events": events[i:i + chunk]},
                                 ensure_ascii=False, separators=(",", ":"))
            await self.hub.send(ws, payload)
        await self.hub.send(ws, json.dumps(
            {"type": "historyDone", "serverTime": now_ms(), "baseline": baseline,
             "current": dict(self.recorder.states), "since": dict(self.recorder.state_ts)},
            ensure_ascii=False, separators=(",", ":")))

    @staticmethod
    def _sub_sig(cfg: dict) -> str:
        """订阅相关配置签名（只改显示名等不触发重连）。
        含 invert / cond / varSet：改判定条件、极性或变量集需要重连并重读基线。"""
        return json.dumps({
            "opcua": cfg.get("opcua", {}),
            "runtime": cfg.get("runtime") or {},
            "stations": [
                (s.get("name"), s.get("ip"),
                 [(c.get("id"), c.get("var"), c.get("varSet") or "GVL", c.get("member"),
                   bool(c.get("invert")), norm_cond(c))
                  for c in s.get("channels", [])])
                for s in cfg.get("stations", [])
            ],
        }, sort_keys=True, ensure_ascii=False)

    # ---- 权限校验 / 用户管理 ----
    @staticmethod
    def _cfg_diff_sections(old: dict, new: dict) -> set:
        keys = set(old.keys()) | set(new.keys())
        changed = set()
        for k in keys:
            if json.dumps(old.get(k), sort_keys=True, ensure_ascii=False) != \
                    json.dumps(new.get(k), sort_keys=True, ensure_ascii=False):
                changed.add(k)
        return changed

    def _check_auth_change(self, old: dict, new: dict, engineer_mode: bool = False):
        oa = old.get("auth") or {}
        na = new.get("auth") or {}
        if oa.get("passwordHash") != na.get("passwordHash") or na.get("username") != BUILTIN_ADMIN:
            raise ValueError("无权修改内置管理员密码")
        ou = {u.get("username"): u for u in (oa.get("users") or [])}
        nu = {u.get("username"): u for u in (na.get("users") or [])}

        def allowed_role(r):
            if engineer_mode:
                return r == "operator"
            return r != "admin"

        for un in set(ou) | set(nu):
            o = ou.get(un)
            n = nu.get(un)
            if o == n:
                continue
            if o is None:
                if not allowed_role((n or {}).get("role")):
                    raise ValueError("无权新增该角色账号")
            elif n is None:
                if not allowed_role(o.get("role")):
                    raise ValueError("无权删除该角色账号")
            else:
                if not allowed_role(o.get("role")) or not allowed_role(n.get("role")):
                    raise ValueError("无权修改该角色账号")

    def _validate_config_permission(self, session: dict, old: dict, new: dict):
        role = session.get("role")
        if session.get("is_boss"):
            return  # 内置管理员 王瑞祥：全部权限
        if role == "admin":
            self._check_auth_change(old, new, engineer_mode=False)
            return
        if role == "engineer":
            self._check_auth_change(old, new, engineer_mode=True)
            return
        if role == "operator":
            changed = self._cfg_diff_sections(old, new)
            extra = changed - {"runtime", "line"}
            if extra:
                raise ValueError(f"操作员无权修改: {', '.join(sorted(extra))}")
            if "line" in changed:
                ol = old.get("line") or {}
                nl = new.get("line") or {}
                for k in set(ol.keys()) | set(nl.keys()):
                    if k in ("startTime", "endTime"):
                        continue
                    if json.dumps(ol.get(k), sort_keys=True) != json.dumps(nl.get(k), sort_keys=True):
                        raise ValueError(f"操作员仅可修改运行时长与上下班时间（不可改 line.{k}）")
            return
        raise ValueError("未知角色，无权限")

    async def _handle_user_op(self, ws, session: dict, data: dict):
        try:
            op = str(data.get("op") or "")
            role = session.get("role")
            is_boss = bool(session.get("is_boss"))
            auth = self.cfg.setdefault("auth", {})
            users = auth.get("users")
            if not isinstance(users, list):
                users = auth["users"] = []

            def can_manage(target_role):
                if is_boss:
                    return True
                if role == "admin":
                    return target_role != "admin"
                if role == "engineer":
                    return target_role == "operator"
                return False

            uname = str(data.get("username") or "").strip()
            if not uname or uname == BUILTIN_ADMIN:
                raise ValueError("用户名无效（不可为内置管理员）")
            if op == "add":
                r = data.get("role")
                if r not in ROLES:
                    raise ValueError("角色无效")
                if not can_manage(r):
                    raise ValueError("无权新增该角色账号")
                pwd = str(data.get("password") or "")
                if not pwd:
                    raise ValueError("密码不能为空")
                if any(u.get("username") == uname for u in users):
                    raise ValueError("用户名已存在")
                users.append({"username": uname, "role": r, "passwordHash": hash_password(pwd)})
            elif op == "delete":
                idx = next((i for i, u in enumerate(users) if u.get("username") == uname), -1)
                if idx < 0:
                    raise ValueError("用户不存在")
                if not can_manage(users[idx].get("role")):
                    raise ValueError("无权删除该角色账号")
                users.pop(idx)
            elif op == "resetPassword":
                idx = next((i for i, u in enumerate(users) if u.get("username") == uname), -1)
                if idx < 0:
                    raise ValueError("用户不存在")
                if not can_manage(users[idx].get("role")):
                    raise ValueError("无权修改该账号")
                pwd = str(data.get("password") or "")
                if not pwd:
                    raise ValueError("密码不能为空")
                users[idx]["passwordHash"] = hash_password(pwd)
            else:
                raise ValueError("不支持的操作")
            self._save_cfg(self.cfg)
            await self.hub.send(ws, json.dumps({"type": "userOpResult", "ok": True}, ensure_ascii=False))
            await self.hub.broadcast(json.dumps({"type": "config", "config": self.cfg},
                                                ensure_ascii=False, separators=(",", ":")))
            log(f"用户管理: {session.get('username')}({role}) {op} {uname}")
        except Exception as e:
            await self.hub.send(ws, json.dumps(
                {"type": "userOpResult", "ok": False, "error": str(e)}, ensure_ascii=False))

    async def _handle_save_config(self, ws, cfg, session=None):
        try:
            if not isinstance(cfg, dict) or "stations" not in cfg:
                raise ValueError("配置缺少 stations")
            if session is not None:
                self._validate_config_permission(session, self.cfg, cfg)
            # 校验
            cfg.setdefault("logging", {})
            cfg.setdefault("web", {})
            cfg.setdefault("opcua", {})
            seen_ch = set()
            for st in cfg["stations"]:
                if not st.get("name") or not st.get("ip"):
                    raise ValueError("站点缺少 name/ip")
                for ch in st.get("channels", []):
                    if not ch.get("id") or not ch.get("var"):
                        raise ValueError("通道缺少 id/var")
                    # 成员可留空：变量本身即信号（无子成员的单 BOOL / 数值变量）
                    if ch.get("cond") is not None:
                        err = check_cond(ch.get("cond"))
                        if err:
                            raise ValueError(f"通道 {ch.get('id')} 判定条件无效: {err}")
                    if ch["id"] in seen_ch:
                        raise ValueError(f"通道 id 重复: {ch['id']}")
                    seen_ch.add(ch["id"])
            rt = cfg.get("runtime")
            if rt is not None:
                if not isinstance(rt, dict) or not rt.get("ip") or not rt.get("var") or not rt.get("member"):
                    raise ValueError("运行时长信号配置缺少 ip/var/member")
                if rt.get("cond") is not None:
                    err = check_cond(rt.get("cond"))
                    if err:
                        raise ValueError(f"运行时长信号判定条件无效: {err}")
                if not rt.get("id"):
                    rt["id"] = "runtime"
            line_cfg = cfg.get("line")
            if line_cfg is not None:
                if not isinstance(line_cfg, dict):
                    raise ValueError("line 配置格式错误")
                if "idealCycleSec" in line_cfg:
                    try:
                        v = float(line_cfg["idealCycleSec"])
                    except Exception:
                        raise ValueError("理论节拍必须为数字")
                    if not (v > 0):
                        raise ValueError("理论节拍必须大于 0")
                    line_cfg["idealCycleSec"] = v
                if "yieldPct" in line_cfg:
                    try:
                        y = float(line_cfg["yieldPct"])
                    except Exception:
                        raise ValueError("良率必须为数字")
                    if not (0 <= y <= 100):
                        raise ValueError("良率必须在 0~100 之间")
                    line_cfg["yieldPct"] = y
                for key in ("startTime", "endTime"):
                    val = line_cfg.get(key)
                    if val is None:
                        continue
                    if not re.match(r"^\d{2}:\d{2}$", str(val)):
                        raise ValueError(f"{key} 格式需为 HH:MM")
                    hh, mm = [int(x) for x in str(val).split(":")]
                    if not (0 <= hh <= 23 and 0 <= mm <= 59):
                        raise ValueError(f"{key} 时间超出范围")
                st_t, et_t = line_cfg.get("startTime"), line_cfg.get("endTime")
                if st_t and et_t:
                    sh, sm = [int(x) for x in str(st_t).split(":")]
                    eh, em = [int(x) for x in str(et_t).split(":")]
                    if eh * 60 + em <= sh * 60 + sm:
                        raise ValueError("下班时间需晚于上班时间")
            retention = int(cfg["logging"].get("retentionDays", 2))
            debounce = int(cfg["logging"].get("debounceMs", 20))
            cfg["logging"]["retentionDays"] = max(1, min(30, retention))
            cfg["logging"]["debounceMs"] = max(0, min(2000, debounce))
            if "auth" not in cfg:
                cfg["auth"] = json.loads(json.dumps(self.cfg.get("auth") or {}))

            sub_changed = self._sub_sig(self.cfg) != self._sub_sig(cfg)
            self._save_cfg(cfg)
            self.cfg = cfg
            self.log.retention_days = cfg["logging"]["retentionDays"]
            self.log.cleanup()
            self.recorder.debounce_ms = cfg["logging"]["debounceMs"]
            if sub_changed:
                await self.source.apply_config(cfg)
            await self.hub.send(ws, '{"type":"configSaved","ok":true}')
            await self.hub.broadcast(json.dumps({"type": "config", "config": cfg},
                                                ensure_ascii=False, separators=(",", ":")))
            log("配置已保存" + ("（重新订阅）" if sub_changed else "（仅显示/日志设置变化，不重连）"))
        except Exception as e:
            await self.hub.send(ws, json.dumps({"type": "configSaved", "ok": False, "error": str(e)},
                                               ensure_ascii=False))

    # ---- 运行 ----
    async def run(self):
        await self.start_source()
        app = web.Application()
        app.router.add_get("/", self.index)
        app.router.add_get("/ct-wave.html", self.index)
        app.router.add_get("/ws", self.ws_handler)
        app.router.add_get("/api/export", self.export_report)
        app.router.add_get("/api/browse", self.browse_station)
        app.router.add_post("/api/probe_alarms", self.probe_alarms)
        runner = web.AppRunner(app)
        await runner.setup()
        host = self.args.host or self.cfg.get("web", {}).get("host", "127.0.0.1")
        port = self.args.port or int(self.cfg.get("web", {}).get("port", 8765))
        site = web.TCPSite(runner, host, port)
        await site.start()
        url = f"http://{host}:{port}/"
        log(f"CT监视及统计 已启动: {url}  (日志目录: {self.log.dir})")
        if not self.args.no_browser:
            open_app_window(url)
        asyncio.create_task(self.hub.flush_loop())
        await asyncio.Event().wait()


def main():
    ap = argparse.ArgumentParser(description="CT 节拍波形监视采集服务")
    ap.add_argument("--config", default=None, help="配置文件路径（默认: 程序目录/config.json）")
    ap.add_argument("--host", default=None)
    ap.add_argument("--port", type=int, default=None)
    ap.add_argument("--no-browser", action="store_true", help="启动后不自动打开浏览器")
    args = ap.parse_args()

    cfg_path = Path(args.config).resolve() if args.config else base_dir() / "config.json"
    app = App(cfg_path, args)
    try:
        asyncio.run(app.run())
    except KeyboardInterrupt:
        log("已退出")


if __name__ == "__main__":
    main()
