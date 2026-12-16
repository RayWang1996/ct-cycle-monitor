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

from aiohttp import WSMsgType, web

try:
    from asyncua import Client
except Exception:  # asyncua 未安装时给明确报错
    Client = None

if hasattr(sys.stdout, "reconfigure"):
    try:
        sys.stdout.reconfigure(encoding="utf-8")
    except Exception:
        pass

RECONCILE_SEC = 5  # 周期对账间隔（全量读当前值，兜底订阅漏通知）
PBKDF2_ITER = 120000  # 管理员密码哈希迭代次数
BUILTIN_ADMIN = "王瑞祥"  # 内置管理员（写死在程序里，全权限）
ROLES = {"admin": "管理员", "engineer": "工程师", "operator": "操作员"}


def hash_password(plain: str, iterations: int = PBKDF2_ITER) -> str:
    """生成 PBKDF2-SHA256 密码哈希：pbkdf2_sha256$<迭代>$<salt_b64>$<hash_b64>"""
    import os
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
    runtime 是顶层独立配置（不与站点通道混放）：{id, station, ip, var, member}"""
    specs = list(cfg.get("stations", []))
    rt = cfg.get("runtime")
    if isinstance(rt, dict) and rt.get("ip") and rt.get("var") and rt.get("member"):
        specs.append({
            "name": "runtime",
            "ip": rt.get("ip"),
            "channels": [{
                "id": rt.get("id") or "runtime",
                "var": rt.get("var"),
                "member": rt.get("member"),
                "type": "worktime",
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


def now_ms() -> int:
    return int(time.time() * 1000)


def log(msg: str):
    print(f"[{datetime.now():%H:%M:%S}] {msg}", flush=True)


# ----------------------------------------------------------------------------
# 文本日志
# ----------------------------------------------------------------------------
class LogStore:
    RE_FILE = re.compile(r"^events-(\d{4})-(\d{2})-(\d{2})\.log$")

    def __init__(self, log_dir: Path, retention_days: int, baseline_provider):
        self.dir = log_dir
        self.dir.mkdir(parents=True, exist_ok=True)
        self.retention_days = max(1, int(retention_days))
        self.baseline_provider = baseline_provider  # callable -> dict[ch_id, 0|1]
        self._fh = None
        self._date = None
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
        if self._fh:
            self._write_baseline_lines()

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

    def last_event_states(self) -> dict:
        """只回放事件行，得到每个通道最后一条事件的值。

        页面显示状态由事件流推导，重启后对账必须以"最后事件值"为基准（不能含 baseline 注释，
        否则重启时把实际值对齐到了 baseline 就不会补发事件，页面仍停在旧事件状态）。"""
        states: dict = {}
        for f in self._sorted_files():
            try:
                with open(f, "r", encoding="utf-8", errors="replace") as fh:
                    for line in fh:
                        if not line or line.startswith("#"):
                            continue
                        parts = line.split()
                        if len(parts) >= 4:
                            states[parts[2]] = 1 if parts[3] in ("1", "true", "True") else 0
            except OSError:
                pass
        return states

    def load_since(self, since_ms: int):
        """按日期顺序读日志。

        返回 (events, baseline):
          events   : [[ts_ms, ch, val], ...]  (仅 ts >= since_ms)
          baseline : {ch: val}  最早出现的 baseline（= 最早事件的初始状态）
        """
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

        events = []
        baseline: dict[str, int] = {}
        base_seen: set[str] = set()
        for _, f in files:
            try:
                with open(f, "r", encoding="utf-8", errors="replace") as fh:
                    for line in fh:
                        line = line.rstrip("\r\n")
                        if not line:
                            continue
                        if line.startswith("#"):
                            m = re.match(r"^#\s*baseline\s+(\S+)\s+([01])\s*$", line)
                            if m and m.group(1) not in base_seen:
                                base_seen.add(m.group(1))
                                baseline[m.group(1)] = int(m.group(2))
                            continue
                        parts = line.split()
                        if len(parts) < 4:
                            continue
                        try:
                            dt = datetime.strptime(parts[0] + " " + parts[1], "%Y-%m-%d %H:%M:%S.%f")
                            ts = int(dt.timestamp() * 1000)
                            val = 1 if parts[3] in ("1", "true", "True") else 0
                        except Exception:
                            continue
                        if ts >= since_ms:
                            events.append([ts, parts[2], val])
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
        try:
            self.states: dict[str, int] = logstore.last_event_states()
        except Exception:
            self.states = {}
        self._pending: dict[str, asyncio.Task] = {}

    def baseline(self) -> dict[str, int]:
        return dict(self.states)

    def set_initial(self, ch: str, val: int):
        """初始化/重连时的当前值（不产生事件；若与旧状态不同则补记事件）。"""
        val = 1 if val else 0
        if ch not in self.states:
            self.states[ch] = val
            return
        if self.states[ch] != val:
            self._commit(ch, val)

    def on_raw_change(self, ch: str, val: int):
        val = 1 if val else 0
        cur = self.states.get(ch)
        if cur is None:
            self.states[ch] = val
            return
        if val == cur:
            # 回弹（bounce back）：取消尚未落盘的变化
            t = self._pending.pop(ch, None)
            if t:
                t.cancel()
            return
        if self.debounce_ms <= 0:
            self._commit(ch, val)
            return
        old = self._pending.pop(ch, None)
        if old:
            old.cancel()
        self._pending[ch] = asyncio.create_task(self._commit_later(ch, val))

    async def _commit_later(self, ch: str, val: int):
        try:
            await asyncio.sleep(self.debounce_ms / 1000.0)
        except asyncio.CancelledError:
            return
        self._pending.pop(ch, None)
        if self.states.get(ch) != val:
            self._commit(ch, val)

    def _commit(self, ch: str, val: int):
        pre = dict(self.states)  # 事件发生前的状态：新文件 baseline 要记录它
        self.states[ch] = val
        ts = datetime.now()
        ts_ms = int(ts.timestamp() * 1000)
        self.log.write_event(ts, ch, val, baseline=pre)
        self.hub.push_events([[ts_ms, ch, val]])


# ----------------------------------------------------------------------------
# OPC UA 采集
# ----------------------------------------------------------------------------
class SubHandler:
    """单站订阅回调：node_map 必须是该站自己的 {nodeid_key: channel_id}。

    注意：不同 PLC 的 NodeId 字符串可能完全相同（PLC 名都是 Inovance-ARM-Linux、
    GVL 变量同名，如多站的 CyFB_st1托盘顶升气缸），不能共用一个全局映射表，
    否则后注册的站会覆盖先注册的站，通知被路由到错误站点（2026-12-15 大坑）。
    """
    def __init__(self, node_map: dict, queue: asyncio.Queue):
        self.node_map = node_map
        self.queue = queue

    def datachange_notification(self, node, val, data_value):
        try:
            key = repair(node.nodeid.to_string())
            ch = self.node_map.get(key)
            if ch:
                self.queue.put_nowait((ch, 1 if val else 0))
        except Exception:
            pass


class OpcCollector:
    def __init__(self, cfg: dict, recorder: Recorder):
        self.cfg = cfg
        self.recorder = recorder
        self.queue: asyncio.Queue = asyncio.Queue()
        self._tasks: list[asyncio.Task] = []
        self._consumer: asyncio.Task | None = None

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
                await asyncio.sleep(3)  # 订阅正常结束（很少见）→ 重连
            except asyncio.CancelledError:
                raise
            except Exception as e:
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

        async with Client(url, timeout=10) as client:
            # 1) 动态取 PLC 名（各站不同）
            plc = None
            for ch_node in await client.get_node("i=85").get_children():
                if await bname(ch_node) == "DeviceSet":
                    for p in await ch_node.get_children():
                        plc = await bname(p)
                        break
            if not plc:
                raise RuntimeError("未找到 DeviceSet/PLC 名")

            # 2) 浏览 GVL，按名字解析节点（中文 NodeId 是 GBK 字节，不能手拼）
            gvl = client.get_node(f"ns=4;s=|var|{plc}.Application.GVL")
            gvl_map = {}
            for ch_node in await gvl.get_children():
                gvl_map[await bname(ch_node)] = ch_node
            if not gvl_map:
                raise RuntimeError(f"GVL 子节点为空 (plc={plc})")

            resolved = []  # (channel_cfg, node)
            local_map: dict[str, str] = {}  # 本站专属 nodeid_key → channel_id（不能跨站共用）
            for c in channels:
                varnode = gvl_map.get(c["var"])
                if varnode is None:
                    log(f"[{name}] 找不到变量: {c['var']}")
                    continue
                member = (c.get("member") or "").strip()
                if not member:
                    # 独立布尔变量（如报警 gLv*St*_xxx）：变量节点本身就是信号
                    node = varnode
                else:
                    kids = {}
                    for k in await varnode.get_children():
                        kids[await bname(k)] = k
                    node = kids.get(member)
                    if node is None:
                        log(f"[{name}] {c['var']} 找不到成员: {member}")
                        continue
                key = repair(node.nodeid.to_string())
                local_map[key] = c["id"]
                resolved.append((c, node))

            if not resolved:
                raise RuntimeError("没有可订阅的通道")

            # 3) 基线读取（重连时与旧状态不同的会补记事件）
            for c, node in resolved:
                try:
                    dv = await node.read_data_value(raise_on_bad_status=False)
                    val = dv.Value.Value if dv.Value is not None else None
                    if val is not None:
                        self.recorder.set_initial(c["id"], 1 if val else 0)
                except Exception as e:
                    log(f"[{name}] 读取基线失败 {c['id']}: {str(e)[:80]}")
            self.recorder.log.write_baseline_snapshot()

            # 4) 订阅（每站独立 SubHandler + 独立映射，避免同名 NodeId 串站）
            handler = SubHandler(local_map, self.queue)
            sub = await client.create_subscription(publish_ms, handler)
            for c, node in resolved:
                await sub.subscribe_data_change(node)
            log(f"[{name}] 已连接 plc={plc}，订阅 {len(resolved)} 个通道")

            # 5) 保持连接 + 周期对账（每 5 秒全量读当前值，与记录状态比对：
            #    订阅若漏了通知，会在下一次对账时补发事件，确保页面状态与实际一致）
            while True:
                await asyncio.sleep(RECONCILE_SEC)
                vals = await asyncio.gather(*[self._read_val(node) for _, node in resolved])
                for (c, _), val in zip(resolved, vals):
                    if val is not None:
                        self.recorder.set_initial(c["id"], 1 if val else 0)

    @staticmethod
    async def _read_val(node):
        dv = await node.read_data_value(raise_on_bad_status=False)
        if dv.Value is not None and dv.Value.Value is not None and dv.StatusCode.value == 0:
            return bool(dv.Value.Value)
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
        for ws in list(self.clients.keys()):
            await self.send(ws, payload)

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
        from urllib.parse import quote
        headers = {
            "Content-Type": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            "Content-Disposition": f"attachment; filename=\"ct_report.xlsx\"; filename*=UTF-8''{quote(filename)}",
        }
        log(f"导出报表: {filename} ({len(data)} bytes)")
        return web.Response(body=data, headers=headers)

    # ---- 变量树浏览（配置弹窗 ⋯ 按钮用，按 IP 自动搜索 GVL 变量/成员；分两级懒加载） ----
    async def _browse_top(self, ip: str) -> dict:
        if Client is None:
            return {"ok": False, "error": "asyncua 未安装"}
        port = int(self.cfg.get("opcua", {}).get("port", 4840))
        url = f"opc.tcp://{ip}:{port}"
        async with Client(url, timeout=8) as c:
            plc = None
            for ch_node in await c.get_node("i=85").get_children():
                if await bname(ch_node) == "DeviceSet":
                    for p in await ch_node.get_children():
                        plc = await bname(p)
                        break
            if not plc:
                return {"ok": False, "error": "未找到 PLC 名（DeviceSet）"}
            gvl = c.get_node(f"ns=4;s=|var|{plc}.Application.GVL")
            names = []
            for ch_node in await gvl.get_children():
                name = await bname(ch_node)
                if name:
                    names.append(name)
            return {"ok": True, "plc": plc, "items": names}

    async def _browse_var_children(self, ip: str, var_name: str) -> dict:
        if Client is None:
            return {"ok": False, "error": "asyncua 未安装"}
        port = int(self.cfg.get("opcua", {}).get("port", 4840))
        url = f"opc.tcp://{ip}:{port}"
        async with Client(url, timeout=8) as c:
            plc = None
            for ch_node in await c.get_node("i=85").get_children():
                if await bname(ch_node) == "DeviceSet":
                    for p in await ch_node.get_children():
                        plc = await bname(p)
                        break
            if not plc:
                return {"ok": False, "error": "未找到 PLC 名（DeviceSet）"}
            gvl = c.get_node(f"ns=4;s=|var|{plc}.Application.GVL")
            target = None
            for ch_node in await gvl.get_children():
                if await bname(ch_node) == var_name:
                    target = ch_node
                    break
            if target is None:
                return {"ok": False, "error": f"找不到变量: {var_name}"}
            kids = []
            for k in await target.get_children():
                kn = await bname(k)
                if kn:
                    kids.append(kn)
            return {"ok": True, "children": kids}

    async def browse_station(self, request):
        ip = (request.query.get("ip") or "").strip()
        var = (request.query.get("var") or "").strip()
        if not ip:
            return web.json_response({"ok": False, "error": "缺少 ip"})
        key = ip if not var else f"{ip}|{var}"
        now = time.time()
        cached = self.browse_cache.get(key)
        if cached and now - cached[0] < 600:
            payload = cached[1]
        else:
            try:
                coro = self._browse_var_children(ip, var) if var else self._browse_top(ip)
                payload = await asyncio.wait_for(coro, timeout=40)
            except Exception as e:
                payload = {"ok": False, "error": f"{type(e).__name__}: {str(e)[:120]}"}
            if payload.get("ok"):
                self.browse_cache[key] = (now, payload)
                log(f"变量树浏览成功: {key} 数量={len(payload.get('items', payload.get('children', [])))}")
            else:
                log(f"变量树浏览失败: {key} {payload.get('error')}")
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
                    since = int(data.get("sinceTs") or 0)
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
        events, baseline = self.log.load_since(since_ms)
        chunk = 5000
        for i in range(0, len(events), chunk):
            payload = json.dumps({"type": "history", "events": events[i:i + chunk]},
                                 ensure_ascii=False, separators=(",", ":"))
            await self.hub.send(ws, payload)
        await self.hub.send(ws, json.dumps(
            {"type": "historyDone", "serverTime": now_ms(), "baseline": baseline,
             "current": dict(self.recorder.states)},
            ensure_ascii=False, separators=(",", ":")))

    @staticmethod
    def _sub_sig(cfg: dict) -> str:
        """订阅相关配置签名（只改显示名等不触发重连）。"""
        return json.dumps({
            "opcua": cfg.get("opcua", {}),
            "runtime": cfg.get("runtime") or {},
            "stations": [
                (s.get("name"), s.get("ip"),
                 [(c.get("id"), c.get("var"), c.get("member")) for c in s.get("channels", [])])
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
                    if not ch.get("member") and ch.get("workRole") != "alarm":
                        raise ValueError("通道缺少成员")
                    if ch["id"] in seen_ch:
                        raise ValueError(f"通道 id 重复: {ch['id']}")
                    seen_ch.add(ch["id"])
            rt = cfg.get("runtime")
            if rt is not None:
                if not isinstance(rt, dict) or not rt.get("ip") or not rt.get("var") or not rt.get("member"):
                    raise ValueError("运行时长信号配置缺少 ip/var/member")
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
                    if val is not None and not re.match(r"^\d{2}:\d{2}$", str(val)):
                        raise ValueError(f"{key} 格式需为 HH:MM")
                st_t, et_t = line_cfg.get("startTime"), line_cfg.get("endTime")
                if st_t and et_t:
                    try:
                        sh, sm = [int(x) for x in str(st_t).split(":")]
                        eh, em = [int(x) for x in str(et_t).split(":")]
                    except Exception:
                        raise ValueError("上班/下班时间格式错误")
                    if not (0 <= sh <= 23 and 0 <= eh <= 23 and 0 <= sm <= 59 and 0 <= em <= 59):
                        raise ValueError("上班/下班时间超出范围")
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
