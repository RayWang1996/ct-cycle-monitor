# -*- coding: utf-8 -*-
"""自测：通道 ON/OFF 极性（invert）+ 变量集（varSet）+ 变量树（GlobalVars → GVL → 任意层成员）

用内存假 OPC UA Client 替换 ct_monitor.Client（不连真实 PLC、不写内部 logs）：
- 模拟 Application →(SerialNumber/Programs 噪声 + GlobalVars → {GVL, AlarmSet, AuxGvl})
- GVL 内含嵌套结构体（Station.mode.Auto、Nest.Lv1.Lv2.Flag）、同名数组元素 HMI_BTN[0..1]、Dimensions 噪声
- 验证：invert 在 基线 / 订阅 / 周期对账 三条路径取反；varSet 跨集解析；member 点分路径/数组下标；
        runtime 伪站（辅助变量集 + invert）；/api/browse（顶层只列 GVL、path 任意深度、数组、缓存、旧调用）；
        GlobalVars 不可浏览时回退 GVL 老路径
"""
import argparse
import asyncio
import json
import sys
import tempfile
import time
import types
from pathlib import Path

APP = Path(__file__).resolve().parent.parent / "app"
sys.path.insert(0, str(APP))

import ct_monitor as cm  # noqa: E402

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")

BASE = "ns=4;s=|var|MockPLC.Application"


class FakeNodeId:
    def __init__(self, s):
        self.s = s

    def to_string(self):
        return self.s


class FakeNode:
    def __init__(self, name, nid, value=None):
        self.name = name
        self.nodeid = FakeNodeId(nid)
        self.value = value
        self.children = []

    def add(self, *kids):
        self.children.extend(kids)
        return self

    async def read_browse_name(self):
        return types.SimpleNamespace(Name=self.name)

    async def get_children(self):
        return list(self.children)

    async def read_data_value(self, raise_on_bad_status=False):
        return types.SimpleNamespace(
            Value=types.SimpleNamespace(Value=self.value),
            StatusCode=types.SimpleNamespace(value=0))

    async def read_data_type(self):
        return types.SimpleNamespace(NamespaceIndex=0, Identifier=None)


class FakeModel:
    """Application → (|vprop| 属性 / Programs / GlobalVars → GVL 变量集)；
    GVL 内含嵌套结构体、同名数组元素、|vprop| Dimensions 噪声节点。"""

    def __init__(self, with_app=True):
        self.device_set = FakeNode("DeviceSet", "ns=2;s=DeviceSet")
        self.plc = FakeNode("MockPLC", "ns=2;s=MockPLC")
        self.device_set.add(self.plc)
        self.objects = FakeNode("Objects", "i=85").add(self.device_set)
        self.app = FakeNode("Application", BASE)
        self.sets = {}
        self.by_id = {"i=85": self.objects, "ns=2;s=DeviceSet": self.device_set}

        # Application 下的 |vprop| / |appo| 非变量节点（变量树里不应出现）
        self.serial = FakeNode("SerialNumber", "ns=4;s=|vprop|MockPLC.Application.SerialNumber", "123")
        self.programs = FakeNode("Programs", "ns=4;s=|appo|MockPLC.Application.Programs")
        self.global_vars = FakeNode("GlobalVars", "ns=4;s=|appo|MockPLC.Application.GlobalVars")
        self.app.add(self.serial, self.programs, self.global_vars)

        def add_set(name):
            s = FakeNode(name, f"{BASE}.{name}")
            self.global_vars.add(s)
            self.sets[name] = s
            self.by_id[s.nodeid.s] = s
            return s

        gvl = add_set("GVL")
        self.wp1 = FakeNode("WP_Done", f"{BASE}.GVL.Cyl1.WP_Done", True)
        self.hp1 = FakeNode("HP_Done", f"{BASE}.GVL.Cyl1.HP_Done", True)
        self.cyl1 = FakeNode("Cyl1", f"{BASE}.GVL.Cyl1").add(self.wp1, self.hp1)
        self.alarm1 = FakeNode("Alarm1", f"{BASE}.GVL.Alarm1", False)
        self.lamp = FakeNode("Lamp", f"{BASE}.GVL.Lamp", False)
        # 数值 / 字符串变量（判定条件用）
        self.temp = FakeNode("温度", f"{BASE}.GVL.温度", 65)
        self.speed = FakeNode("线速", f"{BASE}.GVL.线速", 12.5)
        self.mode_name = FakeNode("名称", f"{BASE}.GVL.名称", "A1")
        gvl.add(self.cyl1, self.alarm1, self.lamp, self.temp, self.speed, self.mode_name)
        self.by_id.update({n.nodeid.s: n for n in
                           (self.cyl1, self.wp1, self.hp1, self.alarm1, self.lamp,
                            self.temp, self.speed, self.mode_name)})

        # 嵌套结构体：Station.mode.Auto / Station.cmd.blnAutoPB
        self.station = FakeNode("Station", f"{BASE}.GVL.Station")
        self.cmd = FakeNode("cmd", f"{BASE}.GVL.Station.cmd")
        self.auto_pb = FakeNode("blnAutoPB", f"{BASE}.GVL.Station.cmd.blnAutoPB", True)
        self.cmd.add(self.auto_pb)
        self.mode = FakeNode("mode", f"{BASE}.GVL.Station.mode")
        self.st_auto = FakeNode("Auto", f"{BASE}.GVL.Station.mode.Auto", True)
        self.mode.add(self.st_auto)
        self.st_state = FakeNode("state", f"{BASE}.GVL.Station.state", 7)
        self.station.add(self.cmd, self.mode, self.st_state)
        gvl.add(self.station)

        # 三层嵌套：Nest.Lv1.Lv2.Flag
        self.nest = FakeNode("Nest", f"{BASE}.GVL.Nest")
        self.lv1 = FakeNode("Lv1", f"{BASE}.GVL.Nest.Lv1")
        self.lv2 = FakeNode("Lv2", f"{BASE}.GVL.Nest.Lv1.Lv2")
        self.deep_flag = FakeNode("Flag", f"{BASE}.GVL.Nest.Lv1.Lv2.Flag", False)
        self.lv2.add(self.deep_flag)
        self.lv1.add(self.lv2)
        self.nest.add(self.lv1)
        gvl.add(self.nest)

        # 数组：HMI_BTN[0] / HMI_BTN[1]（同名兄弟）+ |vprop| Dimensions 噪声
        self.hmi = FakeNode("HMI_BTN", f"{BASE}.GVL.HMI_BTN")
        self.hmi0 = FakeNode("HMI_BTN", f"{BASE}.GVL.HMI_BTN[0]", False)
        self.hmi1 = FakeNode("HMI_BTN", f"{BASE}.GVL.HMI_BTN[1]", True)
        self.dims = FakeNode("Dimensions", "ns=4;s=|vprop|MockPLC.Application.GVL.HMI_BTN.Dimensions", 2)
        self.hmi.add(self.hmi0, self.hmi1, self.dims)
        gvl.add(self.hmi)
        self.by_id.update({n.nodeid.s: n for n in
                           (self.station, self.cmd, self.auto_pb, self.mode, self.st_auto, self.st_state,
                            self.nest, self.lv1, self.lv2, self.deep_flag,
                            self.hmi, self.hmi0, self.hmi1, self.dims)})

        alarm_set = add_set("AlarmSet")
        self.wp2 = FakeNode("WP_Done", f"{BASE}.AlarmSet.Cyl2.WP_Done", False)
        self.hp2 = FakeNode("HP_Done", f"{BASE}.AlarmSet.Cyl2.HP_Done", False)
        self.cyl2 = FakeNode("Cyl2", f"{BASE}.AlarmSet.Cyl2").add(self.wp2, self.hp2)
        self.alarm_old = FakeNode("AlarmOld", f"{BASE}.AlarmSet.AlarmOld", False)
        alarm_set.add(self.cyl2, self.alarm_old)
        self.by_id.update({n.nodeid.s: n for n in
                           (self.cyl2, self.wp2, self.hp2, self.alarm_old)})

        aux = add_set("AuxGvl")
        self.run_flag = FakeNode("RunFlag", f"{BASE}.AuxGvl.Sys.RunFlag", False)
        self.sys = FakeNode("Sys", f"{BASE}.AuxGvl.Sys").add(self.run_flag)
        self.aux_flag = FakeNode("辅助标志", f"{BASE}.AuxGvl.辅助标志", False)
        aux.add(self.sys, self.aux_flag)
        self.by_id.update({n.nodeid.s: n for n in
                           (self.sys, self.run_flag, self.aux_flag)})

        if with_app:
            self.by_id[self.app.nodeid.s] = self.app
        # with_app=False：不注册 Application 节点 → 模拟 Application 不可浏览，走 GVL 老路径

        self.subs = []  # [(handler, sub)]
        self.connects = 0


def make_client_cls(model):
    class FakeClient:
        def __init__(self, url=None, timeout=None, **kwargs):
            self.url = url

        async def __aenter__(self):
            model.connects += 1
            return self

        async def __aexit__(self, *exc):
            return False

        def get_node(self, nid):
            return model.by_id[nid]

        async def create_subscription(self, ms, handler):
            sub = FakeSub(handler)
            model.subs.append((handler, sub))
            return sub

    return FakeClient


class FakeSub:
    def __init__(self, handler):
        self.handler = handler
        self.nodes = []

    async def subscribe_data_change(self, node):
        self.nodes.append(node)


class Req:
    def __init__(self, qs):
        self.query = qs


def build_cfg():
    return {
        "logging": {"retentionDays": 2, "debounceMs": 5},
        "stats": {"minCycleSec": 0},
        "breaks": [],
        "web": {"host": "127.0.0.1", "port": 8798},
        "opcua": {"port": 4840, "publishingIntervalMs": 100},
        "line": {"idealCycleSec": 360, "yieldPct": 100,
                 "startTime": "08:30", "endTime": "20:00"},
        "auth": {
            "username": cm.BUILTIN_ADMIN,
            "passwordHash": cm.hash_password("boss"),
            "users": [{"username": "tester", "role": "admin",
                       "passwordHash": cm.hash_password("test123")}],
        },
        "runtime": {
            "id": "runtime", "station": "L", "ip": "127.0.0.1",
            "var": "Sys", "varSet": "AuxGvl", "member": "RunFlag", "invert": True,
        },
        "stations": [{
            "name": "S1", "ip": "127.0.0.1",
            "channels": [
                {"id": "S1.start1", "var": "Cyl1", "member": "WP_Done",
                 "type": "lift", "label": "顶升1工作", "labels": ["0", "1"],
                 "workRole": "start"},
                {"id": "S1.end1", "var": "Cyl1", "member": "HP_Done",
                 "type": "lift", "label": "顶升1等待", "labels": ["0", "1"],
                 "workRole": "end", "invert": True},
                {"id": "S1.alarm1", "var": "Alarm1", "member": "",
                 "type": "alarm", "label": "报警1", "labels": ["正常", "报警"],
                 "workRole": "alarm"},
                {"id": "S1.aux1", "var": "辅助标志", "varSet": "AuxGvl", "member": "",
                 "type": "alarm", "label": "辅助报警", "labels": ["正常", "报警"],
                 "workRole": "alarm"},
                {"id": "S1.start2", "var": "Cyl2", "varSet": "AlarmSet", "member": "WP_Done",
                 "type": "lift", "label": "跨集工作", "labels": ["0", "1"],
                 "workRole": "start"},
            ],
        }],
    }


async def wait_until(pred, timeout=5.0, what="condition"):
    t0 = time.monotonic()
    while time.monotonic() - t0 < timeout:
        if pred():
            return
        await asyncio.sleep(0.02)
    raise AssertionError(f"等待超时: {what}")


async def main():
    tmp = Path(tempfile.mkdtemp(prefix="ct_test_invert_"))
    orig_base_dir, orig_client, orig_reconcile = cm.base_dir, cm.Client, cm.RECONCILE_SEC
    cm.base_dir = lambda: tmp  # 日志写临时目录，不碰内部 app/logs
    model = FakeModel()
    cm.Client = make_client_cls(model)
    cm.RECONCILE_SEC = 0.3
    try:
        # ---- 纯函数 / 配置签名 ----
        assert cm.to_logical({"invert": True}, False) == 1
        assert cm.to_logical({"invert": True}, True) == 0
        assert cm.to_logical({}, True) == 1 and cm.to_logical({}, False) == 0
        # 判定条件 cond：数值 =/≠/>/≥/</≤
        assert cm.to_logical({"cond": {"op": "eq", "value": 65}}, 65) == 1
        assert cm.to_logical({"cond": {"op": "ne", "value": 0}}, 65) == 1
        assert cm.to_logical({"cond": {"op": "gt", "value": 60}}, 65) == 1
        assert cm.to_logical({"cond": {"op": "gt", "value": 65}}, 65) == 0
        assert cm.to_logical({"cond": {"op": "ge", "value": 65}}, 65) == 1
        assert cm.to_logical({"cond": {"op": "lt", "value": 60}}, 65) == 0
        assert cm.to_logical({"cond": {"op": "le", "value": 65}}, 65) == 1
        # 字符串 =/≠
        assert cm.to_logical({"cond": {"op": "eq", "value": "A1"}}, "A1") == 1
        assert cm.to_logical({"cond": {"op": "ne", "value": "A1"}}, "A1") == 0
        assert cm.to_logical({"cond": {"op": "ne", "value": "A1"}}, "B2") == 1
        assert cm.to_logical({"cond": {"op": "eq", "value": "A1"}}, "B2") == 0
        # cond 优先于 invert；无效原始值 → 0
        assert cm.to_logical({"cond": {"op": "gt", "value": 60}, "invert": True}, 65) == 1
        assert cm.to_logical({"cond": {"op": "gt", "value": 60}}, None) == 0
        # cond 校验
        assert cm.check_cond({"op": "gt", "value": 1}) == ""
        assert cm.check_cond({"op": "eq", "value": "x"}) == ""
        assert cm.check_cond({"op": "bad", "value": 1}) != ""
        assert cm.check_cond({"op": "gt", "value": "x"}) != ""
        assert cm.check_cond({"op": "eq", "value": True}) != ""
        assert cm.check_cond("bad") != ""
        print("[1] to_logical / check_cond OK")

        cfg = build_cfg()
        specs = cm.station_specs(cfg)
        rt_spec = next(s for s in specs if s["name"] == "runtime")
        assert rt_spec["channels"][0]["varSet"] == "AuxGvl"
        assert rt_spec["channels"][0]["invert"] is True
        assert any(c.get("varSet") == "AlarmSet" for c in specs[0]["channels"])
        cfg_rt_cond = json.loads(json.dumps(cfg, ensure_ascii=False))
        cfg_rt_cond["runtime"]["cond"] = {"op": "gt", "value": 60}
        rt_spec2 = next(s for s in cm.station_specs(cfg_rt_cond) if s["name"] == "runtime")
        assert rt_spec2["channels"][0]["cond"] == {"op": "gt", "value": 60}
        print("[2] station_specs 透传 varSet/invert/cond OK")

        sig0 = cm.App._sub_sig(cfg)
        for mutate in (
            lambda c: c["stations"][0]["channels"][0].__setitem__("invert", True),
            lambda c: c["stations"][0]["channels"][0].__setitem__("varSet", "AuxGvl"),
            lambda c: c["stations"][0]["channels"][0].__setitem__("cond", {"op": "gt", "value": 1}),
            lambda c: c["runtime"].__setitem__("invert", False),
            lambda c: c["runtime"].__setitem__("varSet", "GVL"),
            lambda c: c["runtime"].__setitem__("cond", {"op": "eq", "value": "x"}),
        ):
            c2 = json.loads(json.dumps(cfg, ensure_ascii=False))
            mutate(c2)
            assert cm.App._sub_sig(c2) != sig0, "invert/varSet/cond 变化应改变订阅签名"
        c_cond_a = json.loads(json.dumps(cfg, ensure_ascii=False))
        c_cond_a["stations"][0]["channels"][0]["cond"] = {"op": "gt", "value": 1}
        c_cond_b = json.loads(json.dumps(c_cond_a, ensure_ascii=False))
        c_cond_b["stations"][0]["channels"][0]["cond"]["value"] = 2
        assert cm.App._sub_sig(c_cond_a) != cm.App._sub_sig(c_cond_b), "判定阈值变化应改变订阅签名"
        c_disp = json.loads(json.dumps(cfg, ensure_ascii=False))
        c_disp["stations"][0]["channels"][0]["label"] = "只改显示名"
        assert cm.App._sub_sig(c_disp) == sig0, "只改显示名不应触发重连"
        print("[3] _sub_sig 包含 invert/varSet/cond OK")

        # ---- SubHandler 单元 ----
        q = asyncio.Queue()
        h = cm.SubHandler({"k1": ("ch1", {"invert": True}), "k2": ("ch2", {"invert": False}),
                           "k3": ("ch3", {"cond": {"op": "gt", "value": 60}}),
                           "k4": ("ch4", {"cond": {"op": "eq", "value": "A1"}})}, q)
        n1 = FakeNode("n1", "k1")
        n2 = FakeNode("n2", "k2")
        n3 = FakeNode("n3", "k3")
        n4 = FakeNode("n4", "k4")
        h.datachange_notification(n1, False, None)
        h.datachange_notification(n1, True, None)
        h.datachange_notification(n2, True, None)
        h.datachange_notification(n2, False, None)
        h.datachange_notification(n3, 50, None)
        h.datachange_notification(n3, 65, None)
        h.datachange_notification(n4, "A1", None)
        h.datachange_notification(n4, "B2", None)
        got = [q.get_nowait() for _ in range(8)]
        assert got == [("ch1", 1), ("ch1", 0), ("ch2", 1), ("ch2", 0),
                       ("ch3", 0), ("ch3", 1), ("ch4", 1), ("ch4", 0)], got
        print("[4] SubHandler 取反/条件判定映射 OK")

        # ---- 启动采集（假 Client） ----
        cfg_path = tmp / "config.json"
        cfg_path.write_text(json.dumps(cfg, ensure_ascii=False, indent=2), encoding="utf-8")
        args = argparse.Namespace(config=str(cfg_path), host="127.0.0.1", port=8798, no_browser=True)
        app = cm.App(cfg_path, args)
        await app.start_source()

        expected = {
            "S1.start1": 1,   # WP_Done raw True，不取反
            "S1.end1": 0,     # HP_Done raw True，invert → 0
            "S1.alarm1": 0,
            "S1.aux1": 0,     # AuxGvl.辅助标志（跨集，中文名）
            "S1.start2": 0,   # AlarmSet.Cyl2.WP_Done（跨集）
            "runtime": 1,     # AuxGvl.Sys.RunFlag raw False，invert → 1
        }
        await wait_until(lambda: len(app.recorder.states) >= 6, what="初始基线状态")
        assert app.recorder.states == expected, app.recorder.states
        assert len(model.subs) == 2, f"应有两个站连接（S1 + runtime），实际 {len(model.subs)}"
        # 每个站只订阅自己的通道
        sub_counts = sorted(len(sub.nodes) for _, sub in model.subs)
        assert sub_counts == [1, 5], sub_counts
        print("[5] 基线读取（含跨集 + 取反 + runtime）OK:", app.recorder.states)

        # ---- 订阅通知取反 ----
        def notify(node, val):
            node.value = val
            for handler, sub in model.subs:
                if node in sub.nodes:
                    handler.datachange_notification(node, val, None)

        notify(model.wp1, False)          # 正常通道 raw 1→0 → 逻辑 0
        notify(model.hp1, False)          # 取反通道 raw 1→0 → 逻辑 1
        notify(model.run_flag, True)      # 取反 runtime raw 0→1 → 逻辑 0
        await wait_until(lambda: app.recorder.states["S1.start1"] == 0
                         and app.recorder.states["S1.end1"] == 1
                         and app.recorder.states["runtime"] == 0, what="订阅取反")
        print("[6] 订阅通知取反 OK")

        # ---- 周期对账（无订阅通知）取反 ----
        model.alarm1.value = True                          # 正常通道 → 逻辑 1
        model.hp1.value = True                             # 取反通道 raw ON → 逻辑 0
        await wait_until(lambda: app.recorder.states["S1.alarm1"] == 1
                         and app.recorder.states["S1.end1"] == 0, timeout=4.0, what="周期对账取反")
        print("[7] 周期对账取反 OK")

        # ---- 日志写入的是逻辑值 ----
        if app.log._fh:
            app.log._fh.flush()
        log_file = next((tmp / "logs").glob("events-*.log"))
        log_text = log_file.read_text(encoding="utf-8")
        assert "S1.end1 1" in log_text and "S1.end1 0" in log_text
        assert "runtime 0" in log_text
        print("[8] 日志为逻辑值 OK")

        # ---- /api/browse 三级接口 ----
        async def browse(qs):
            resp = await app.browse_station(Req(qs))
            return json.loads(resp.text)

        r = await browse({"ip": "127.0.0.1"})
        assert r["ok"] and r["items"] == ["GVL", "AlarmSet", "AuxGvl"], r  # 只列 GlobalVars 下的 GVL，不含 SerialNumber/Programs/Tasks
        r = await browse({"ip": "127.0.0.1", "set": "AlarmSet"})
        assert r["ok"] and r["children"] == ["Cyl2", "AlarmOld"], r
        r = await browse({"ip": "127.0.0.1", "set": "AlarmSet", "var": "Cyl2"})
        assert r["ok"] and r["children"] == ["WP_Done", "HP_Done"], r
        r = await browse({"ip": "127.0.0.1", "set": "GVL", "var": "Cyl1"})
        assert r["ok"] and r["children"] == ["WP_Done", "HP_Done"], r
        r = await browse({"ip": "127.0.0.1", "set": "AuxGvl", "var": "辅助标志"})
        assert r["ok"] and r["children"] == [], r
        r = await browse({"ip": "127.0.0.1", "var": "Lamp"})  # 旧调用：无 set 默认 GVL
        assert r["ok"] and r["children"] == [], r
        r = await browse({"ip": "127.0.0.1", "set": "NoSuch"})
        assert not r["ok"] and "找不到变量集" in r["error"], r
        r = await browse({"ip": "127.0.0.1", "set": "AlarmSet", "var": "NoSuch"})
        assert not r["ok"] and "找不到变量" in r["error"], r

        # ---- 变量树：过滤噪声 + nodes.hasKids + 任意深度 path + 同名数组元素 ----
        r = await browse({"ip": "127.0.0.1", "set": "GVL"})
        assert r["ok"], r
        gvl_names = r["children"]
        assert "Dimensions" not in gvl_names, gvl_names
        by_name = {n["name"]: n for n in r["nodes"]}
        assert by_name["Cyl1"]["hasKids"] is True and by_name["Lamp"]["hasKids"] is False, r["nodes"]
        assert [n["name"] for n in r["nodes"]] == gvl_names

        i_st = gvl_names.index("Station")
        r = await browse({"ip": "127.0.0.1", "set": "GVL", "path": str(i_st)})
        assert r["ok"] and r["children"] == ["cmd", "mode", "state"], r
        i_mode = r["children"].index("mode")
        r = await browse({"ip": "127.0.0.1", "set": "GVL", "path": f"{i_st}.{i_mode}"})
        assert r["ok"] and r["children"] == ["Auto"] and r["nodes"] == [{"name": "Auto", "hasKids": False}], r
        # 三层嵌套 Nest.Lv1.Lv2.Flag（任意深度）
        i_nest = gvl_names.index("Nest")
        r = await browse({"ip": "127.0.0.1", "set": "GVL", "path": f"{i_nest}.0.0"})
        assert r["ok"] and r["children"] == ["Flag"], r
        # 同名数组元素 + Dimensions 过滤
        i_hmi = gvl_names.index("HMI_BTN")
        r = await browse({"ip": "127.0.0.1", "set": "GVL", "path": str(i_hmi)})
        assert r["ok"] and r["children"] == ["HMI_BTN[0]", "HMI_BTN[1]"], r
        assert r["nodes"] == [{"name": "HMI_BTN[0]", "hasKids": False},
                              {"name": "HMI_BTN[1]", "hasKids": False}], r
        # 越界/错误 path
        r = await browse({"ip": "127.0.0.1", "set": "GVL", "path": "999"})
        assert not r["ok"] and "节点不存在" in r["error"], r
        r = await browse({"ip": "127.0.0.1", "set": "GVL", "path": "a.b"})
        assert not r["ok"] and "path 参数错误" in r["error"], r

        # ---- 选中节点才读类型（node=1）：bool / number / string / other ----
        i_temp = gvl_names.index("温度")
        r = await browse({"ip": "127.0.0.1", "set": "GVL", "path": str(i_temp), "node": "1"})
        assert r["ok"] and r["valType"] == "number" and r["value"] == 65 and r["name"] == "温度", r
        i_name = gvl_names.index("名称")
        r = await browse({"ip": "127.0.0.1", "set": "GVL", "path": str(i_name), "node": "1"})
        assert r["ok"] and r["valType"] == "string" and r["value"] == "A1", r
        i_lamp = gvl_names.index("Lamp")
        r = await browse({"ip": "127.0.0.1", "set": "GVL", "path": str(i_lamp), "node": "1"})
        assert r["ok"] and r["valType"] == "bool" and r["value"] is False, r
        r = await browse({"ip": "127.0.0.1", "set": "GVL", "path": str(i_st), "node": "1"})
        assert r["ok"] and r["valType"] == "other" and r["value"] is None, r
        i_mode2 = (await browse({"ip": "127.0.0.1", "set": "GVL", "path": str(i_st)}))["children"].index("mode")
        r = await browse({"ip": "127.0.0.1", "set": "GVL", "path": f"{i_st}.{i_mode2}.0", "node": "1"})
        assert r["ok"] and r["valType"] == "bool" and r["value"] is True, r
        i_state = (await browse({"ip": "127.0.0.1", "set": "GVL", "path": str(i_st)}))["children"].index("state")
        r = await browse({"ip": "127.0.0.1", "set": "GVL", "path": f"{i_st}.{i_state}", "node": "1"})
        assert r["ok"] and r["valType"] == "number" and r["value"] == 7, r
        r = await browse({"ip": "127.0.0.1", "set": "GVL", "node": "1"})
        assert not r["ok"] and "缺少 path" in r["error"], r
        r = await browse({"ip": "127.0.0.1", "set": "GVL", "path": "999", "node": "1"})
        assert not r["ok"] and "节点不存在" in r["error"], r

        assert "127.0.0.1" in app.browse_cache
        assert "127.0.0.1|AlarmSet" in app.browse_cache
        assert "127.0.0.1|AlarmSet|Cyl2" in app.browse_cache
        assert "127.0.0.1|GVL|Lamp" in app.browse_cache
        assert f"127.0.0.1|GVL|p:{i_st}" in app.browse_cache
        assert f"127.0.0.1|GVL|p:{i_temp}|n" in app.browse_cache
        print("[9] /api/browse：GlobalVars 变量集/任意深度 path/数组/node 类型/缓存/旧调用兼容 OK")

        # ---- 保存配置触发重新订阅（invert 变化） ----
        cfg2 = json.loads(json.dumps(app.cfg, ensure_ascii=False))
        cfg2["stations"][0]["channels"][0]["invert"] = True
        assert cm.App._sub_sig(app.cfg) != cm.App._sub_sig(cfg2)

        await app.source.stop()
        if app.log._fh:
            app.log._fh.close()

        # ---- Application 不可浏览 → 回退 GVL 老路径 ----
        model2 = FakeModel(with_app=False)
        cm.Client = make_client_cls(model2)
        app2 = cm.App(cfg_path, argparse.Namespace(config=str(cfg_path), host="127.0.0.1",
                                                   port=8799, no_browser=True))
        r = await app2._browse_top("127.0.0.1")
        assert r["ok"] and r["items"] == ["GVL"], r
        r = await app2._browse_set_vars("127.0.0.1", "GVL")
        assert r["ok"] and set(r["children"]) == {"Cyl1", "Alarm1", "Lamp", "温度", "线速", "名称",
                                                   "Station", "Nest", "HMI_BTN"}, r
        r = await app2._browse_var_children("127.0.0.1", "Cyl1", "GVL")
        assert r["ok"] and r["children"] == ["WP_Done", "HP_Done"], r
        r = await app2._browse_set_vars("127.0.0.1", "AlarmSet")
        assert not r["ok"] and "找不到变量集" in r["error"], r

        rec2 = cm.Recorder(cm.LogStore(tmp / "fallback_logs", 2, lambda: {}), cm.Hub(), 0)
        cfg2 = {"opcua": {}, "stations": [{"name": "S1", "ip": "127.0.0.1", "channels": [
            {"id": "S1.start1", "var": "Cyl1", "member": "WP_Done", "type": "lift",
             "workRole": "start"}]}]}
        col2 = cm.OpcCollector(cfg2, rec2)
        await col2.start()
        await wait_until(lambda: rec2.states.get("S1.start1") == 1, what="回退 GVL 采集")
        await col2.stop()
        if rec2.log._fh:
            rec2.log._fh.close()
        print("[10] Application 不可浏览回退 GVL 老路径 OK")

        # ---- member 点分路径 / 同名数组下标解析（采集端） ----
        model3 = FakeModel()
        cm.Client = make_client_cls(model3)
        rec3 = cm.Recorder(cm.LogStore(tmp / "deep_logs", 2, lambda: {}), cm.Hub(), 0)
        cfg3 = {"opcua": {}, "stations": [{"name": "S1", "ip": "127.0.0.1", "channels": [
            {"id": "S1.deep", "var": "Station", "member": "mode.Auto", "type": "lift", "workRole": "start"},
            {"id": "S1.arr", "var": "HMI_BTN", "member": "HMI_BTN[1]", "type": "lift", "workRole": "end"},
            {"id": "S1.nest", "var": "Nest", "member": "Lv1.Lv2.Flag", "type": "lift", "workRole": "none"},
            {"id": "S1.bad", "var": "Station", "member": "mode.NotExist", "type": "lift", "workRole": "none"},
            # 无子成员的普通通道（非报警）：member 留空 → 变量节点本身即信号
            {"id": "S1.lamp", "var": "Lamp", "member": "", "type": "lift", "workRole": "none"},
        ]}]}
        col3 = cm.OpcCollector(cfg3, rec3)
        await col3.start()
        await wait_until(lambda: rec3.states.get("S1.deep") == 1 and rec3.states.get("S1.arr") == 1
                         and rec3.states.get("S1.nest") == 0 and rec3.states.get("S1.lamp") == 0,
                         what="深层成员解析")
        assert "S1.bad" not in rec3.states, rec3.states
        await col3.stop()
        if rec3.log._fh:
            rec3.log._fh.close()
        print("[11] member 点分路径/数组下标/普通通道空成员解析 OK")

        # ---- 判定条件 cond 采集（基线 / 订阅 / 周期对账） ----
        model4 = FakeModel()
        cm.Client = make_client_cls(model4)
        rec4 = cm.Recorder(cm.LogStore(tmp / "cond_logs", 2, lambda: {}), cm.Hub(), 0)
        cfg4 = {"opcua": {}, "stations": [{"name": "S1", "ip": "127.0.0.1", "channels": [
            {"id": "S1.temp", "var": "温度", "member": "", "type": "lift", "workRole": "start",
             "cond": {"op": "gt", "value": 60}},
            {"id": "S1.name", "var": "名称", "member": "", "type": "lift", "workRole": "end",
             "cond": {"op": "eq", "value": "A1"}},
            {"id": "S1.speed", "var": "线速", "member": "", "type": "lift", "workRole": "none",
             "cond": {"op": "ge", "value": 12.5}},
        ]}]}
        col4 = cm.OpcCollector(cfg4, rec4)
        await col4.start()
        await wait_until(lambda: rec4.states == {"S1.temp": 1, "S1.name": 1, "S1.speed": 1},
                         what="条件判定基线")
        # 订阅通知：温度 65→50 跌破阈值 60 → 逻辑 0
        for handler, sub in model4.subs:
            if model4.temp in sub.nodes:
                handler.datachange_notification(model4.temp, 50, None)
        await wait_until(lambda: rec4.states["S1.temp"] == 0, what="条件判定订阅")
        # 周期对账：无订阅通知直接改值 70 → 逻辑恢复 1
        model4.temp.value = 70
        await wait_until(lambda: rec4.states["S1.temp"] == 1, timeout=4.0, what="条件判定周期对账")
        await col4.stop()
        if rec4.log._fh:
            rec4.log._fh.close()
        print("[12] 判定条件 cond 采集（基线/订阅/周期对账）OK")

        print("INVERT-VARSET TEST OK")
    finally:
        cm.base_dir, cm.Client, cm.RECONCILE_SEC = orig_base_dir, orig_client, orig_reconcile


if __name__ == "__main__":
    asyncio.run(main())
