# -*- coding: utf-8 -*-
"""自测报表导出：临时目录造日志 -> exporter.build_report -> openpyxl 校验"""
import json
import sys
import tempfile
from datetime import datetime, timedelta
from pathlib import Path

APP_DIR = Path(__file__).resolve().parent.parent / "app"
sys.path.insert(0, str(APP_DIR))

import ct_monitor as cm  # noqa: E402
import exporter  # noqa: E402

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")

# 测试用固定配置（与真实产线无关，使用示例站点 A1 / F 与示例通道 id）
cfg = {
    "logging": {"retentionDays": 2, "debounceMs": 20},
    "stats": {"minCycleSec": 2},
    "breaks": [],
    "stations": [
        {"name": "A1", "ip": "192.0.2.10", "channels": [
            {"id": "A1.start1", "var": "DemoCylinderA", "label": "Demo A", "type": "lift", "workRole": "start"},
            {"id": "A1.end1", "var": "DemoCylinderA", "label": "Demo A", "type": "lift", "workRole": "end"},
            {"id": "A1.alarm1", "var": "DemoAlarmA", "label": "Demo Alarm", "member": "", "type": "alarm", "workRole": "alarm"},
        ]},
        {"name": "F", "ip": "192.0.2.10", "channels": [
            {"id": "F.start1", "var": "DemoCylinderF", "label": "Demo F", "type": "lift", "workRole": "start"},
            {"id": "F.end1", "var": "DemoCylinderF", "label": "Demo F", "type": "lift", "workRole": "end"},
        ]},
    ],
}
tmp = Path(tempfile.mkdtemp(prefix="ct_test_logs_"))
log = cm.LogStore(tmp, 2, lambda: {})
base = datetime.now().replace(microsecond=0)


def ev(sec, ch, val):
    log.write_event(base + timedelta(seconds=sec), ch, val)


# A1.lift1: 3 个有效周期 (5s / 4s / 6s) + 1 个 1s 短脉冲(应被过滤)
ev(0, "A1.start1", 1); ev(5, "A1.end1", 1)
ev(12, "A1.start1", 1); ev(16, "A1.end1", 1)
ev(30, "A1.start1", 1); ev(31, "A1.end1", 1)      # dur=1s -> 忽略
ev(34, "A1.start1", 1); ev(40, "A1.end1", 1)      # gap=3s, dur=6s -> 有效
# F.lift1: 2 个周期 (6s / 5s)
ev(2, "F.start1", 1); ev(8, "F.end1", 1)
ev(10, "F.start1", 1); ev(15, "F.end1", 1)        # gap=2s (不小于2) -> 有效
# 报警通道 A1.alarm1: 2 次报警（2s / 5s，累计 7s）
ev(1, "A1.alarm1", 1); ev(3, "A1.alarm1", 0)
ev(20, "A1.alarm1", 1); ev(25, "A1.alarm1", 0)

cycles = exporter.collect_cycles(cfg, log)
a1 = [c for c in cycles if c["station"] == "A1"]
f1 = [c for c in cycles if c["station"] == "F"]
print("A1 cycles:", [round(c["dur"], 2) for c in a1])
print("F cycles:", [round(c["dur"], 2) for c in f1])
assert sorted(round(c["dur"], 2) for c in a1) == [4.0, 5.0, 6.0], "A1 过滤/统计不对"
assert sorted(round(c["dur"], 2) for c in f1) == [5.0, 6.0], "F 过滤/统计不对"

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
assert rows == 5, f"周期明细行数应为 5, 实际 {rows}"
ws0 = wb["总览"]
vals = {}
for row in ws0.iter_rows(min_row=1, max_row=60, values_only=True):
    if row and row[0] in ("站点", "排名"):
        pass
# 找站点汇总里 A1 的行
found_a1 = None
for row in ws0.iter_rows(min_row=1, max_row=80, values_only=True):
    if row and row[1] == "A1" and isinstance(row[0], int):
        found_a1 = row
        break
print("A1 summary row:", found_a1[:15] if found_a1 else None)
assert found_a1 and found_a1[4] == 3 and abs(found_a1[5] - 5.0) < 1e-6, "A1 汇总不对 (产量/平均)"
# 全厂等待统计：A1 waits [7,3] + F waits [2] => 3 次，平均 4.0
kv = {row[0]: row[1] for row in ws0.iter_rows(min_row=1, max_row=80, values_only=True) if row and row[0]}
print("全厂等待:", kv.get("等待次数"), kv.get("等待平均(s)"), "总产量:", kv.get("总产量(件)"))
assert kv.get("等待次数") == 3 and abs(kv.get("等待平均(s)") - 4.0) < 1e-6
assert kv.get("总产量(件)") == 5

# 产量统计：合计行 A1=3, F=2, 总=5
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
assert tot_row[col["A1"]] == 3 and tot_row[col["F"]] == 2 and tot_row[-1] == 5

# 等待时间统计：A1 通道行 等待次数 2、平均 5.0、最大 7、最小 3
ws_w = wb["等待时间统计"]
a1_w = None
for row in ws_w.iter_rows(values_only=True):
    if row and row[0] == "A1" and isinstance(row[2], str) and row[2] == "DemoCylinderA":
        a1_w = row
        break
print("A1 等待行:", a1_w[:12] if a1_w else None)
assert a1_w and a1_w[3] == 2 and abs(a1_w[4] - 5.0) < 1e-6 and abs(a1_w[8] - 7.0) < 1e-6 and abs(a1_w[9] - 3.0) < 1e-6

print("charts 总览:", len(ws0._charts), " 用时分布:", len(wb["用时分布"]._charts),
      " 时段趋势:", len(wb["时段趋势"]._charts), " 产量统计:", len(ws_p._charts))
print("ALL OK")

# 报警统计 Sheet：A1.alarm1 触发 2 次、累计 7.0s
assert "报警统计" in wb.sheetnames, "缺少报警统计 Sheet"
ws_a = wb["报警统计"]
a1_alarm = None
for row in ws_a.iter_rows(values_only=True):
    if row and row[1] == "A1" and row[4] == "A1.alarm1":
        a1_alarm = row
        break
print("A1.alarm1 行:", a1_alarm[:11] if a1_alarm else None)
assert a1_alarm and a1_alarm[5] == 2 and abs(a1_alarm[6] - 7.0) < 1e-6, "报警统计不对"
assert kv.get("报警触发次数(次)") == 2, "总览报警触发次数不对"
print("ALARM OK")
