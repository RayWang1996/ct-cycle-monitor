# -*- coding: utf-8 -*-
"""自测报表导出：临时目录造电平日志 -> exporter.build_report -> openpyxl 校验

覆盖新口径：
- 工作 = 工作通道 TRUE 且 等待通道 FALSE；等待通道 TRUE（不管工作是否为 TRUE）或双 OFF 都算等待
- 等待优先（工作仍 TRUE 时等待通道变 TRUE -> 结束工作）；双 OFF 间隔算等待时间
- 工作角色“无”（显式 workRole=none）不参与配对/周期/统计
- 按小时报警汇总：触发记在触发时刻所在小时，时长跨整点切分
"""
import json
import shutil
import sys
import tempfile
from collections import defaultdict
from datetime import datetime, timedelta
from pathlib import Path

APP_DIR = Path(__file__).resolve().parent.parent / "app"
sys.path.insert(0, str(APP_DIR))

import ct_monitor as cm  # noqa: E402
import exporter  # noqa: E402

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")

cfg = json.loads((APP_DIR / "config.json").read_text(encoding="utf-8"))
# 测试用固定参数（不受线上配置里手动修改的阈值/休息时段影响）
cfg["stats"] = {"minCycleSec": 2}
cfg["breaks"] = []
# D.start2 设为工作角色“无”（显式 none）：即使有电平事件也不参与配对/统计
for st in cfg["stations"]:
    for ch in st["channels"]:
        if ch.get("id") == "D.start2":
            ch["workRole"] = "none"

tmp = Path(tempfile.mkdtemp(prefix="ct_test_logs_"))
log = cm.LogStore(tmp, 2, lambda: {})
base = datetime.now().replace(microsecond=0)
fixed = base.replace(hour=4, minute=59, second=58)  # 跨整点 05:00:00 的固定报警时段
_raw = []


def ev(sec, ch, val):
    _raw.append((base + timedelta(seconds=sec), ch, val))


def ev_at(dt, ch, val):
    _raw.append((dt, ch, val))


# ---------- 合并口径单测（与页面 mergeCylRaw 同逻辑） ----------
# 等待优先：工作 0→5000，等待 3000→4000 -> 0-3000 工作 / 3000-4000 等待 / 4000-5000 工作
seq = exporter._cyl_state_events([([(0, 1), (5000, 0)], 0)], [([(3000, 1), (4000, 0)], 0)])
assert seq == [(0, 1), (3000, 0), (4000, 1), (5000, 0)], f"等待优先合并不对: {seq}"
# 同毫秒：工作下降 + 等待上升 -> 只出一次 1→0
seq = exporter._cyl_state_events([([(0, 1), (5000, 0)], 0)], [([(5000, 1)], 0)])
assert seq == [(0, 1), (5000, 0)], f"同毫秒合并不对: {seq}"
# 初始电平：工作 TRUE 且 等待 FALSE -> 初始工作；双 TRUE -> 初始等待（不出状态变化）
assert exporter._cyl_state_events([([(1000, 0)], 1)], []) == [(1000, 0)]
assert exporter._cyl_state_events([([(1000, 0)], 1)], [([], 1)]) == []
assert exporter._cyl_state_events([([], 1)], [([], 1)]) == []
# 多通道同组：工作 = 任一工作通道 TRUE；等待 = 任一等待通道 TRUE（等待优先）
seq = exporter._cyl_state_events(
    [([(0, 1), (10, 0)], 0), ([(2, 1), (20, 0)], 0)],   # 两个工作通道
    [([(15, 1), (18, 0)], 0)],                          # 一个等待通道
)
assert seq == [(0, 1), (15, 0), (18, 1), (20, 0)], f"多通道 OR 合并/等待优先不对: {seq}"
# 多等待通道：任一等待 TRUE 即等待
seq = exporter._cyl_state_events(
    [([(0, 1), (10, 0)], 0)],
    [([(3, 1), (4, 0)], 0), ([(6, 1), (7, 0)], 0)],
)
assert seq == [(0, 1), (3, 0), (4, 1), (6, 0), (7, 1), (10, 0)], f"多等待通道不对: {seq}"
print("_cyl_state_events OK")

# ---------- 工作角色分组（工作n/等待n） ----------
cfg_grp = {"stations": [{"name": "Z", "channels": [
    {"id": "Z.w1", "type": "lift", "workRole": "start3", "var": "V1", "label": "三组"},
    {"id": "Z.w2", "type": "lift", "workRole": "start3", "var": "V2"},
    {"id": "Z.d1", "type": "lift", "workRole": "end3", "var": "V3"},
    {"id": "Z.d2", "type": "lift", "workRole": "end3", "var": "V4"},
    {"id": "Z.n1", "type": "lift", "workRole": "none", "var": "V5"},
    {"id": "Z.s1", "type": "lift", "workRole": "start5", "var": "V6"},
    {"id": "Z.e5", "type": "lift", "workRole": "end5", "var": "V7"},
]}]}
zcy = exporter.station_cylinders(cfg_grp)
assert len(zcy["Z"]) == 2, zcy
idx3, lab3, var3, ups3, dns3 = zcy["Z"][0]
assert idx3 == 1 and lab3 == "三组" and ups3 == ["Z.w1", "Z.w2"] and dns3 == ["Z.d1", "Z.d2"], zcy
assert zcy["Z"][1][3] == ["Z.s1"] and zcy["Z"][1][4] == ["Z.e5"], zcy
rmap = exporter.station_role_map(cfg_grp["stations"][0])
assert rmap["Z.w1"] == ("start", 3) and rmap["Z.d2"] == ("end", 3) and "Z.n1" not in rmap
print("station_cylinders / station_role_map OK")

# ---------- 工作角色解析 ----------
assert exporter._work_role({"id": "D.start2", "member": "WP_Done", "workRole": "none"}) == "", "显式 none 应返回无角色"
assert exporter._work_role({"id": "X.start3", "workRole": ""}) == "start", "空 workRole 回退 id 后缀 start"
assert exporter._work_role({"id": "X.end3", "workRole": ""}) == "end", "空 workRole 回退 id 后缀 end"
assert exporter._work_role({"id": "J.ch1_5904", "member": "WP_Done", "workRole": ""}) == "start", "空 workRole 回退成员名 WP_Done"
assert exporter._work_role({"id": "J.ch1_5905", "member": "HP_Done"}) == "end", "成员名 HP_Done -> 等待"
assert exporter._work_role({"id": "X.any", "workRole": "start7"}) == "start", "显式 start7"
assert exporter._work_role({"id": "X.any", "workRole": "end10"}) == "end", "显式 end10"
print("_work_role OK")

# ---------- 工作时间 = 上班~下班 ∩ 运行时长信号 TRUE ----------
day_ms = int(datetime.now().replace(hour=0, minute=0, second=0, microsecond=0).timestamp() * 1000)
cfg_wt = {"runtime": {"id": "runtime", "var": "X"},
          "line": {"startTime": "08:30", "endTime": "20:00"}}
evs_wt = [
    (day_ms + 8 * 3600000, "runtime", 1),          # 08:00 开灯（上班前）
    (day_ms + 10 * 3600000, "runtime", 0),         # 10:00 关灯
    (day_ms + 11 * 3600000, "runtime", 1),         # 11:00 开灯
]
segs = exporter.work_time_segments(cfg_wt, evs_wt, {}, day_ms, day_ms + 86400000,
                                   now_ms=day_ms + 15 * 3600000)
assert segs == [(day_ms + 8 * 3600000 + 30 * 60000, day_ms + 10 * 3600000),
                (day_ms + 11 * 3600000, day_ms + 15 * 3600000)], segs
# 报警统计仅计工作时间：上班前触发的报警不计次数；跨入工作时间的时长只计重叠部分
cfg_aw = {"runtime": {"id": "runtime", "var": "X"}, "line": {"startTime": "08:30", "endTime": "20:00"},
          "stations": [{"name": "S", "channels": [
              {"id": "S.alarm1", "type": "alarm", "label": "A", "var": "V", "workRole": "alarm"}]}]}
evs_aw = [
    (day_ms + 8 * 3600000 + 20 * 60000, "runtime", 1),        # 08:20 开灯
    (day_ms + 8 * 3600000 + 24 * 60000, "runtime", 0),        # 08:24 关灯
    (day_ms + 8 * 3600000 + 40 * 60000, "runtime", 1),        # 08:40 开灯
    (day_ms + 9 * 3600000, "runtime", 0),                     # 09:00 关灯
    (day_ms + 8 * 3600000 + 25 * 60000, "S.alarm1", 1),       # 08:25 报警（上班前，工作时间外）
    (day_ms + 8 * 3600000 + 50 * 60000, "S.alarm1", 0),       # 08:50 解除
]
res_aw = exporter.collect_alarm_stats(cfg_aw, evs_aw, {}, now_ms=day_ms + 10 * 3600000)
assert res_aw[0]["count"] == 0, f"工作时间外触发不应计数: {res_aw[0]['count']}"
assert abs(res_aw[0]["dur_sec"] - 600.0) < 1e-6, f"应只计 08:40-08:50 共 600s: {res_aw[0]['dur_sec']}"
assert res_aw[0]["last_trig"] is None, "工作时间外触发不应更新最近触发"
print("work_time_segments / 报警仅计工作时间 OK")

# ---------- 构造电平事件（按时间升序写入，保持日志时间顺序） ----------
# 报警统计仅计工作时间：测试当天窗口覆盖全天，且运行时长信号从 fixed 前 10 秒起全程 TRUE
cfg["line"] = dict(cfg.get("line") or {})
cfg["line"]["startTime"] = "00:00"
cfg["line"]["endTime"] = "23:59"
ev_at(fixed - timedelta(seconds=10), "runtime", 1)
# A1 气缸（工作=A1.start1，等待=A1.end1）：工作段 5s / 4s / 1s(过滤) / 6s；等待段 7s / 14s / 3s
ev(0, "A1.start1", 1)
ev(5, "A1.start1", 0); ev(5, "A1.end1", 1)
ev(12, "A1.end1", 0); ev(12, "A1.start1", 1)
ev(16, "A1.start1", 0); ev(16, "A1.end1", 1)
ev(30, "A1.end1", 0); ev(30, "A1.start1", 1)
ev(31, "A1.start1", 0); ev(31, "A1.end1", 1)      # 工作段 1s -> 忽略
ev(34, "A1.end1", 0); ev(34, "A1.start1", 1)      # 等待 3s, 工作段 6s -> 有效
ev(40, "A1.start1", 0); ev(40, "A1.end1", 1)

# F 气缸（工作=F.start1，等待=F.end1）：验证等待优先 + 双 OFF 算等待
# 工作段 2→8(6s)：t=8 等待=TRUE 时工作仍=TRUE，仍按等待处理（等待优先，结束工作）
# 等待 8→12(4s)；工作段 12→15(3s)；双 OFF 等待 15→17(2s)；工作段 17→20(3s)
ev(2, "F.start1", 1)
ev(8, "F.end1", 1)                                # 工作通道仍 TRUE，但等待通道 TRUE -> 等待
ev(10, "F.start1", 0)
ev(12, "F.end1", 0); ev(12, "F.start1", 1)        # 等待 4s -> 工作开始
ev(15, "F.start1", 0)                             # 双 OFF -> 等待
ev(17, "F.start1", 1)                             # 双 OFF 等待 2s -> 工作开始
ev(20, "F.end1", 1); ev(20, "F.start1", 0)        # 工作段 3s

# D.start2 角色=无：事件应被忽略（不参与配对/周期/统计）
ev(1, "D.start2", 1); ev(7, "D.start2", 0); ev(7, "D.end2", 1); ev(12, "D.end2", 0)

# 报警通道 A1.alarm1：2 次报警（2s / 5s，累计 7s）
ev(1, "A1.alarm1", 1); ev(3, "A1.alarm1", 0)
ev(20, "A1.alarm1", 1); ev(25, "A1.alarm1", 0)
# 报警通道 F.alarm1：跨整点 04:59:58 → 05:00:03（5s，触发记在 04 点，时长切分 2s + 3s）
ev_at(fixed, "F.alarm1", 1)
ev_at(fixed + timedelta(seconds=5), "F.alarm1", 0)

for ts, ch, val in sorted(_raw, key=lambda x: x[0]):
    log.write_event(ts, ch, val)

cycles = exporter.collect_cycles(cfg, log)
a1 = [c for c in cycles if c["station"] == "A1"]
f1 = [c for c in cycles if c["station"] == "F"]
print("A1 cycles:", [round(c["dur"], 2) for c in a1])
print("F cycles:", [round(c["dur"], 2) for c in f1])
assert sorted(round(c["dur"], 2) for c in a1) == [4.0, 5.0, 6.0], "A1 过滤/统计不对"
assert sorted(round(c["dur"], 2) for c in f1) == [3.0, 3.0, 6.0], "F 等待优先/双 OFF 口径不对"
assert round(min(c["gap"] for c in f1 if c["gap"] is not None), 2) == 2.0, "F 双 OFF 等待 2s 不对"
assert not [c for c in cycles if c["station"] == "D"], "角色为无的通道不应产生周期"

data, fname = exporter.build_report(cfg, log)
out = Path(tempfile.gettempdir()) / "ct_report_test.xlsx"
out.write_bytes(data)
print("report:", fname, len(data), "bytes ->", out)

from openpyxl import load_workbook  # noqa: E402

wb = load_workbook(out)
print("sheets:", wb.sheetnames)
assert "产量统计" in wb.sheetnames and "等待时间统计" in wb.sheetnames
ws = wb["周期明细"]
rows = ws.max_row - 1
print("周期明细 rows:", rows)
assert rows == 6, f"周期明细行数应为 6, 实际 {rows}"
ws0 = wb["总览"]
# 找站点汇总里 A1 的行
found_a1 = None
for row in ws0.iter_rows(min_row=1, max_row=80, values_only=True):
    if row and row[1] == "A1" and isinstance(row[0], int):
        found_a1 = row
        break
print("A1 summary row:", found_a1[:15] if found_a1 else None)
assert found_a1 and found_a1[4] == 3 and abs(found_a1[5] - 5.0) < 1e-6, "A1 汇总不对 (产量/平均)"
# 全厂等待统计：A1 waits [7,3] + F waits [4,2] => 4 次，平均 4.0
kv = {row[0]: row[1] for row in ws0.iter_rows(min_row=1, max_row=80, values_only=True) if row and row[0]}
print("全厂等待:", kv.get("等待次数"), kv.get("等待平均(s)"), "总产量:", kv.get("总产量(件)"))
assert kv.get("等待次数") == 4 and abs(kv.get("等待平均(s)") - 4.0) < 1e-6
assert kv.get("总产量(件)") == 6

# 产量统计：合计行 A1=3, F=3, 总=6
ws_p = wb["产量统计"]
hdr_row = None
tot_row = None
for row in ws_p.iter_rows(values_only=True):
    if row and row[0] == "日期":
        hdr_row = list(row)
    if row and row[0] == "合计":
        tot_row = row
print("产量合计行:", tot_row)
assert hdr_row and tot_row
col = {n: hdr_row.index(n) for n in ("A1", "F")}
assert tot_row[col["A1"]] == 3 and tot_row[col["F"]] == 3 and tot_row[-1] == 6

# 等待时间统计：A1 通道行 等待次数 2、平均 5.0、最大 7、最小 3
ws_w = wb["等待时间统计"]
a1_w = None
f_w = None
for row in ws_w.iter_rows(values_only=True):
    if row and isinstance(row[2], str) and row[2].startswith("CyFB"):
        if row[0] == "A1" and a1_w is None:
            a1_w = row
        if row[0] == "F" and f_w is None:
            f_w = row
print("A1 等待行:", a1_w[:10] if a1_w else None)
print("F 等待行:", f_w[:10] if f_w else None)
assert a1_w and a1_w[3] == 2 and abs(a1_w[4] - 5.0) < 1e-6 and abs(a1_w[8] - 7.0) < 1e-6 and abs(a1_w[9] - 3.0) < 1e-6
assert f_w and f_w[3] == 2 and abs(f_w[4] - 3.0) < 1e-6 and abs(f_w[8] - 4.0) < 1e-6 and abs(f_w[9] - 2.0) < 1e-6

print("charts 总览:", len(ws0._charts), " 用时分布:", len(wb["用时分布"]._charts),
      " 时段趋势:", len(wb["时段趋势"]._charts), " 产量统计:", len(ws_p._charts))

# 报警统计 Sheet：A1.alarm1 触发 2 次、累计 7.0s；全厂 3 次（含 F.alarm1）
assert "报警统计" in wb.sheetnames, "缺少报警统计 Sheet"
ws_a = wb["报警统计"]
a1_alarm = None
for row in ws_a.iter_rows(values_only=True):
    if row and row[1] == "A1" and row[4] == "A1.alarm1":
        a1_alarm = row
        break
print("A1.alarm1 行:", a1_alarm[:11] if a1_alarm else None)
assert a1_alarm and a1_alarm[5] == 2 and abs(a1_alarm[6] - 7.0) < 1e-6, "报警统计不对"
assert kv.get("报警触发次数(次)") == 3, "总览报警触发次数不对"

# 按小时报警汇总：与按已知报警段独立算出的分小时数一致（含跨整点切分）
hourly_actual = {}
hourly_total = None
found_sec = False
for row in ws_a.iter_rows(values_only=True):
    if not row or row[0] is None:
        continue
    if isinstance(row[0], str) and row[0].startswith("按小时报警汇总"):
        found_sec = True
        continue
    if not found_sec:
        continue
    if row[0] == "小时":
        continue
    if row[0] == "合计":
        hourly_total = (row[1], row[2])
        break
    if isinstance(row[0], str):
        hourly_actual[row[0]] = (row[1], row[2])
assert found_sec and hourly_total is not None, "缺少按小时报警汇总/合计"

spans = [
    (base + timedelta(seconds=1), base + timedelta(seconds=3)),     # A1.alarm1 第 1 次
    (base + timedelta(seconds=20), base + timedelta(seconds=25)),   # A1.alarm1 第 2 次
    (fixed, fixed + timedelta(seconds=5)),                          # F.alarm1 跨 05:00
]


def _hk(ms):
    return datetime.fromtimestamp(ms / 1000.0).strftime("%Y-%m-%d %H:00")


exp_cnt = defaultdict(int)
exp_dur = defaultdict(float)
for s_dt, e_dt in spans:
    s_ms, e_ms = int(s_dt.timestamp() * 1000), int(e_dt.timestamp() * 1000)
    exp_cnt[_hk(s_ms)] += 1
    t = s_ms
    while t < e_ms:
        dt0 = datetime.fromtimestamp(t / 1000.0).replace(minute=0, second=0, microsecond=0)
        seg_end = min(e_ms, int(dt0.timestamp() * 1000) + 3600000)
        exp_dur[_hk(t)] += (seg_end - t) / 1000.0
        t = seg_end
exp_keys = sorted(k for k in (set(exp_cnt) | set(exp_dur)) if exp_cnt.get(k, 0) > 0 or exp_dur.get(k, 0.0) > 0)
print("按小时报警 rows:", sorted(hourly_actual.items()), "合计:", hourly_total)
assert sorted(hourly_actual.keys()) == exp_keys, f"按小时报警小时行不对: {sorted(hourly_actual.keys())} != {exp_keys}"
for k in exp_keys:
    ac, ad = hourly_actual[k]
    assert ac == exp_cnt.get(k, 0), f"{k} 触发次数不对: {ac} != {exp_cnt.get(k, 0)}"
    assert abs(ad - round(exp_dur.get(k, 0.0), 1)) < 1e-6, f"{k} 时长不对: {ad} != {round(exp_dur.get(k, 0.0), 1)}"
assert hourly_total[0] == 3 and abs(hourly_total[1] - 12.0) < 1e-6, f"按小时合计不对: {hourly_total}"
h_fixed = _hk(int(fixed.timestamp() * 1000))
h_next = _hk(int((fixed + timedelta(seconds=5)).timestamp() * 1000))
assert h_fixed != h_next and h_next in hourly_actual, "跨小时报警时长应切分到下一小时"
print("ALARM + HOURLY OK")

shutil.rmtree(tmp, ignore_errors=True)
print("ALL OK")
