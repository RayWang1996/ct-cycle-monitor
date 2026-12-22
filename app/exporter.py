# -*- coding: utf-8 -*-
"""CT 节拍统计报表导出（Excel .xlsx，依赖 openpyxl）

数据来源：logs/events-YYYY-MM-DD.log（保留期全量）
口径与前端统计页一致：
  工作 = 工作通道 TRUE 且 等待通道 FALSE；等待通道 TRUE（不管工作通道是否为 TRUE）或 双 OFF 均算等待
  周期 = 一个完整工作段的用时（秒）；等待 = 上一次工作段结束 → 下一次工作段开始
  过滤：工作段用时 < minCycleSec 或 上次结束→本次开始 < minCycleSec 的周期不计入（报表不含被忽略周期）
"""
import io
import json
import re
import statistics
from collections import defaultdict
from datetime import date, datetime, timedelta


def _fmt_ts(ms):
    dt = datetime.fromtimestamp(ms / 1000.0)
    return f"{dt:%Y-%m-%d %H:%M:%S}.{ms % 1000:03d}"


DEFAULT_BREAKS = ["10:30-10:35", "15:30-15:35"]  # 每日休息时段


def parse_breaks(cfg):
    """解析 config.breaks（["HH:MM-HH:MM", ...]），返回 [(开始分钟, 结束分钟), ...]。"""
    raw = cfg.get("breaks")
    if not isinstance(raw, list):
        raw = DEFAULT_BREAKS
    out = []
    for item in raw:
        try:
            if isinstance(item, str) and "-" in item:
                s, e = item.split("-", 1)
            elif isinstance(item, dict):
                s, e = item.get("start"), item.get("end")
            else:
                continue
            sh, sm = [int(x) for x in s.split(":")]
            eh, em = [int(x) for x in e.split(":")]
            if (0 <= sh <= 23 and 0 <= eh <= 23 and 0 <= sm <= 59 and 0 <= em <= 59
                    and (eh * 60 + em) > (sh * 60 + sm)):
                out.append((sh * 60 + sm, eh * 60 + em))
        except Exception:
            continue
    return out


def break_overlap_ms(t0_ms, t1_ms, breaks):
    """[t0, t1] 与每日休息时段重叠的毫秒数（跨天按每日重复计算）。"""
    if not (t1_ms > t0_ms) or not breaks:
        return 0
    total = 0
    d = datetime.fromtimestamp(t0_ms / 1000.0).date()
    d2 = datetime.fromtimestamp(t1_ms / 1000.0).date()
    day = d
    while day <= d2:
        base_ms = int(datetime(day.year, day.month, day.day).timestamp() * 1000)
        for sm, em in breaks:
            bs = base_ms + sm * 60000
            be = base_ms + em * 60000
            if be <= t0_ms or bs >= t1_ms:
                continue
            total += min(t1_ms, be) - max(t0_ms, bs)
        day += timedelta(days=1)
    return total


def collect_off_spans(cfg, events, initial=None):
    """关灯休息区间 [(start_ms, end_ms)]：运行时长通道 1→0（关灯）起，0→1（开灯）止；
    若日志结束时仍处关灯状态，末段延伸到极大值（视为仍在休息）。
    initial: load_since 返回的 baseline（若日志初始运行时信号=1，则首个 0 事件视为关灯）。"""
    rt = cfg.get("runtime") if isinstance(cfg.get("runtime"), dict) else {}
    rt_id = rt.get("id") or "runtime"
    spans = []
    off_start = None
    init = (initial or {}).get(rt_id)
    st = (1 if init else 0) if init is not None else None
    for ts, ch, val in events:
        if ch != rt_id:
            continue
        v = 1 if val else 0
        if st is None:
            st = v
            continue
        if v == st:
            continue
        if st == 1 and v == 0:
            off_start = ts
        elif st == 0 and v == 1 and off_start is not None:
            spans.append((off_start, ts))
            off_start = None
        st = v
    if st == 0 and off_start is not None:
        spans.append((off_start, 10 ** 15))
    return spans


def rest_overlap_ms(t0_ms, t1_ms, breaks, off_spans):
    """[t0,t1] 与休息时间重叠的毫秒数：固定休息(breaks) ∪ 关灯休息(off_spans)，区间合并去重。"""
    if not (t1_ms > t0_ms):
        return 0
    segs = []
    if breaks:
        d = datetime.fromtimestamp(t0_ms / 1000.0).date()
        d2 = datetime.fromtimestamp(t1_ms / 1000.0).date()
        day = d
        while day <= d2:
            base_ms = int(datetime(day.year, day.month, day.day).timestamp() * 1000)
            for sm, em in breaks:
                bs = base_ms + sm * 60000
                be = base_ms + em * 60000
                if be <= t0_ms or bs >= t1_ms:
                    continue
                segs.append((max(bs, t0_ms), min(be, t1_ms)))
            day += timedelta(days=1)
    for a, b in off_spans:
        if b <= t0_ms or a >= t1_ms:
            continue
        segs.append((max(a, t0_ms), min(b, t1_ms)))
    if not segs:
        return 0
    segs.sort()
    total = 0
    cur_s, cur_e = segs[0]
    for s, e in segs[1:]:
        if s <= cur_e:
            cur_e = max(cur_e, e)
        else:
            total += cur_e - cur_s
            cur_s, cur_e = s, e
    total += cur_e - cur_s
    return total


def _parse_hm(val, default_min):
    try:
        hh, mm = [int(x) for x in str(val).strip().split(":")]
        if 0 <= hh <= 23 and 0 <= mm <= 59:
            return hh * 60 + mm
    except Exception:
        pass
    return default_min


def compute_runtime_seconds_today(cfg, events, baseline, now=None):
    """今日运行时长（秒）：[上班, 下班] 窗口内 运行时长信号=TRUE 的累计，扣除固定休息重叠（与页面口径一致）。"""
    now = now or datetime.now()
    line = cfg.get("line") if isinstance(cfg.get("line"), dict) else {}
    sm = _parse_hm(line.get("startTime"), 8 * 60 + 30)
    em = _parse_hm(line.get("endTime"), 20 * 60)
    t_start = datetime(now.year, now.month, now.day, sm // 60, sm % 60)
    t_end = datetime(now.year, now.month, now.day, em // 60, em % 60)
    t_now = min(now, t_end)
    if t_now <= t_start:
        return 0.0
    t0ms = int(t_start.timestamp() * 1000)
    t1ms = int(t_now.timestamp() * 1000)
    rt = cfg.get("runtime") if isinstance(cfg.get("runtime"), dict) else {}
    rt_id = rt.get("id") or "runtime"
    breaks = parse_breaks(cfg)
    init = (baseline or {}).get(rt_id)
    st = 1 if init else 0
    on_start = None
    acc_ms = 0

    def add_interval(a, b):
        nonlocal acc_ms
        aa, bb = max(a, t0ms), min(b, t1ms)
        if bb > aa:
            acc_ms += (bb - aa) - break_overlap_ms(aa, bb, breaks)

    for ts, ch, val in events:
        if ch != rt_id:
            continue
        v = 1 if val else 0
        if v == st:
            continue
        if st == 0 and v == 1:
            on_start = ts
        elif st == 1 and v == 0 and on_start is not None:
            add_interval(on_start, ts)
            on_start = None
        st = v
    if st == 1:
        add_interval(on_start if on_start is not None else t0ms, t1ms)
    return max(0.0, acc_ms / 1000.0)


def station_today_outputs(cycles, now=None):
    """各站当日产量：按通道统计当日（按结束时间落在今天）完成周期数，站产量取该站各通道最大值。"""
    now = now or datetime.now()
    day_start = datetime(now.year, now.month, now.day).timestamp() * 1000
    cnt = defaultdict(int)
    for c in cycles:
        if c["fall"] >= day_start:
            cnt[(c["station"], c["idx"])] += 1
    out = defaultdict(int)
    for (st_name, _idx), n in cnt.items():
        if n > out[st_name]:
            out[st_name] = n
    return out


def _pct(sorted_vals, p):
    n = len(sorted_vals)
    if n == 0:
        return None
    if n == 1:
        return sorted_vals[0]
    k = (n - 1) * p
    f = int(k)
    c = min(f + 1, n - 1)
    return sorted_vals[f] + (sorted_vals[c] - sorted_vals[f]) * (k - f)


def summarize(vals):
    if not vals:
        return {"n": 0, "mean": None, "median": None, "max": None, "min": None,
                "range": None, "stdev": None, "p90": None, "p95": None, "p99": None}
    s = sorted(vals)
    n = len(s)
    med = s[n // 2] if n % 2 == 1 else (s[n // 2 - 1] + s[n // 2]) / 2
    return {
        "n": n,
        "mean": sum(s) / n,
        "median": med,
        "max": s[-1],
        "min": s[0],
        "range": s[-1] - s[0],
        "stdev": statistics.stdev(s) if n > 1 else 0.0,
        "p90": _pct(s, 0.90),
        "p95": _pct(s, 0.95),
        "p99": _pct(s, 0.99),
    }


def _work_role(ch):
    """通道工作角色：start=工作（工作通道）/ end=等待（等待通道）/ none=无（显式不参与配对与统计）。
    优先 workRole；空值按旧规则兼容：id 后缀（.startN / .endN）→ 成员名（WP_Done / HP_Done）。"""
    r = ch.get("workRole")
    if r == "none":
        return ""
    if r in ("start", "end"):
        return r
    m = re.search(r"\.(start|end)\d+$", str(ch.get("id") or ""), re.IGNORECASE)
    if m:
        return m.group(1).lower()
    mname = ch.get("member")
    if mname == "WP_Done":
        return "start"
    if mname == "HP_Done":
        return "end"
    return ""


def _pair_key(station, ch):
    """配对键：同站 startN / endN 按 id 序号配对；其它按 var 配对。"""
    m = re.search(r"\.(?:start|end)(\d+)$", str(ch.get("id") or ""), re.IGNORECASE)
    return f"{station}#{m.group(1)}" if m else f"{station}#v:{ch.get('var')}"


def station_cylinders(cfg):
    """按站提取通道组（工作/等待通道配对，与前端合并轨逻辑一致）。返回 {station: [(idx, label, var, up_id, dn_id), ...]}"""
    out = {}
    for st in cfg.get("stations", []):
        sname = st.get("name")
        groups = {}
        for ch in st.get("channels", []):
            if ch.get("type") != "lift" or ch.get("disabled"):
                continue
            key = _pair_key(sname, ch)
            g = groups.setdefault(key, {"up": None, "dn": None, "label": ch.get("label") or ch.get("var")})
            role = _work_role(ch)
            if role == "start":
                g["up"] = ch
            elif role == "end":
                g["dn"] = ch
            if (not g.get("label")) and ch.get("label"):
                g["label"] = ch["label"]
        lst = []
        for idx, (key, g) in enumerate(groups.items(), 1):
            if g["up"] and g["dn"]:
                var = g["up"].get("var") or g["dn"].get("var")
                lst.append((idx, g["label"], var, g["up"].get("id"), g["dn"].get("id")))
        out[sname] = lst
    return out


def _cyl_state_events(work_evs, wait_evs, work_base, wait_base):
    """按电平合并一个气缸的工作/等待通道，返回状态跳变列表 [(ts_ms, 0|1), ...]（与页面 mergeCylRaw 一致）。

    口径：工作 = 工作通道 TRUE 且 等待通道 FALSE → 1；
          等待通道 TRUE（不管工作通道是否为 TRUE）或 双 OFF → 0（等待）。
    对两通道全部跳变（上升+下降沿）与初始状态求 state = work && !wait，只输出真实状态变化；
    同一毫秒的跳变合并后再求状态（等待优先）。
    work_evs / wait_evs: [(ts_ms, 0|1), ...]，按时间升序。
    """
    evs = [(ts, 0, 1 if v else 0) for ts, v in work_evs] + [(ts, 1, 1 if v else 0) for ts, v in wait_evs]
    evs.sort(key=lambda x: (x[0], x[1]))
    w = 1 if work_base else 0
    q = 1 if wait_base else 0
    st = 1 if (w and not q) else 0
    out = []
    i, n = 0, len(evs)
    while i < n:
        t = evs[i][0]
        while i < n and evs[i][0] == t:
            if evs[i][1] == 0:
                w = evs[i][2]
            else:
                q = evs[i][2]
            i += 1
        ns = 1 if (w and not q) else 0
        if ns != st:
            out.append((t, ns))
            st = ns
    return out


def collect_cycles(cfg, logstore):
    """从保留期全部日志计算有效周期列表（已按过滤规则剔除短周期；用时/等待已扣除休息时段）。
    周期口径（与页面一致）：工作通道 TRUE 且 等待通道 FALSE 为工作；等待通道 TRUE 或双 OFF 为等待；
    一个完整工作段 = 1 个周期（= 1 件）；等待 = 上一工作段结束 → 下一工作段开始。"""
    min_sec = float((cfg.get("stats") or {}).get("minCycleSec", 2))
    breaks = parse_breaks(cfg)
    events, baseline = logstore.load_since(0)
    off_spans = collect_off_spans(cfg, events, baseline)
    ev_by_ch = defaultdict(list)  # ch_id -> [(ts_ms, 0|1), ...]
    for ts, ch, val in events:
        ev_by_ch[ch].append((ts, 1 if val else 0))

    cycles = []
    cyls_map = station_cylinders(cfg)
    for st in cfg.get("stations", []):
        sname = st.get("name")
        for idx, label, var, up_id, dn_id in cyls_map.get(sname, []):
            # up_id = 工作通道（start），dn_id = 等待通道（end）
            seq = _cyl_state_events(
                ev_by_ch.get(up_id, []), ev_by_ch.get(dn_id, []),
                baseline.get(up_id, 0), baseline.get(dn_id, 0),
            )
            pending_rise = None
            pending_gap = None
            prev_fall = None
            for t, v in seq:
                if v == 1:
                    pending_rise = t
                    pending_gap = (max(0.0, (t - prev_fall - rest_overlap_ms(prev_fall, t, breaks, off_spans)) / 1000.0)
                                   if prev_fall is not None else None)
                elif pending_rise is not None:
                    dur = max(0.0, (t - pending_rise - rest_overlap_ms(pending_rise, t, breaks, off_spans)) / 1000.0)
                    bad = dur < min_sec or (pending_gap is not None and pending_gap < min_sec)
                    if not bad:
                        cycles.append({
                            "station": sname, "ip": st.get("ip"),
                            "idx": idx, "label": label, "var": var,
                            "rise": pending_rise, "fall": t,
                            "dur": dur, "gap": pending_gap,
                        })
                    pending_rise = None
                    pending_gap = None
                    prev_fall = t
                else:
                    prev_fall = t
    cycles.sort(key=lambda c: (c["rise"], c["station"] or "", c["idx"]))
    return cycles


def _hour_key(ms):
    return datetime.fromtimestamp(ms / 1000.0).strftime("%Y-%m-%d %H:00")


def alarm_channels(cfg):
    """配置中的报警通道（type=alarm，跳过已禁用通道）：返回 [{station, id, label, var}]。"""
    out = []
    for st in cfg.get("stations", []):
        sname = st.get("name")
        for ch in st.get("channels", []):
            if ch.get("type") == "alarm" and not ch.get("disabled"):
                out.append({
                    "station": sname,
                    "id": ch.get("id"),
                    "label": ch.get("label") or ch.get("var") or ch.get("id"),
                    "var": ch.get("var") or "",
                })
    return out


def collect_alarm_stats(cfg, events, baseline=None, now_ms=None):
    """按报警通道重建报警段并汇总（与页面报警统计同口径）。
    触发次数 = 0→1 上升沿次数；时长 = 报警持续秒数；日志结束时仍为 1 的报警持续到当前时刻。"""
    if now_ms is None:
        now_ms = int(datetime.now().timestamp() * 1000)
    baseline = baseline or {}
    by_ch = defaultdict(list)
    for ts, ch, val in events:
        by_ch[ch].append((ts, 1 if val else 0))
    result = []
    for info in alarm_channels(cfg):
        cid = info["id"]
        evs = by_ch.get(cid, [])
        st = 1 if baseline.get(cid) else 0
        on_start = evs[0][0] if (st == 1 and evs) else (now_ms if st == 1 else None)
        triggered = False
        spans = []
        for ts, v in evs:
            if v == st:
                continue
            if v == 1:
                on_start = ts
                triggered = True
            elif v == 0 and on_start is not None:
                spans.append({"s": on_start, "e": ts, "triggered": triggered, "active": False})
                on_start = None
                triggered = False
            st = v
        active = st == 1
        if active and on_start is not None:
            spans.append({"s": on_start, "e": now_ms, "triggered": triggered, "active": True})
        count = sum(1 for sp in spans if sp["triggered"])
        durs = [max(0.0, (sp["e"] - sp["s"]) / 1000.0) for sp in spans]
        last_trig = max((sp["s"] for sp in spans if sp["triggered"]), default=None)
        result.append({
            **info, "spans": spans, "count": count, "active": active,
            "dur_sec": sum(durs), "max_sec": (max(durs) if durs else None),
            "mean_sec": (sum(durs) / len(durs)) if durs else None,
            "last_trig": last_trig,
        })
    return result


def build_workbook(cfg, cycles, logstore):
    from openpyxl import Workbook
    from openpyxl.chart import BarChart, LineChart, Reference
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    now = datetime.now()
    min_sec = float((cfg.get("stats") or {}).get("minCycleSec", 2))

    HDR_FILL = PatternFill("solid", fgColor="1F4E78")
    HDR_FONT = Font(bold=True, color="FFFFFF")
    TITLE_FONT = Font(bold=True, size=14)
    SECTION_FONT = Font(bold=True, size=12)
    TOP_FILL = PatternFill("solid", fgColor="FFF2CC")
    thin = Side(style="thin", color="BFBFBF")
    BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)
    CENTER = Alignment(horizontal="center")

    def put_header(ws, row, headers, col0=1):
        for i, h in enumerate(headers):
            c = ws.cell(row=row, column=col0 + i, value=h)
            c.fill = HDR_FILL
            c.font = HDR_FONT
            c.alignment = CENTER
            c.border = BORDER
        return row + 1

    def put_row(ws, row, values, col0=1, numfmt="0.00"):
        for i, v in enumerate(values):
            c = ws.cell(row=row, column=col0 + i, value=v)
            c.border = BORDER
            if numfmt and isinstance(v, float):
                c.number_format = numfmt
        return row + 1

    def put_kv(ws, row, key, val):
        a = ws.cell(row=row, column=1, value=key)
        a.font = Font(bold=True)
        b = ws.cell(row=row, column=2, value=val)
        b.alignment = Alignment(wrap_text=True, vertical="top")
        return row + 1

    def set_widths(ws, widths):
        for i, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(i)].width = w

    cyls_map = station_cylinders(cfg)
    stations = []
    for st in cfg.get("stations", []):
        name = st.get("name")
        cyc = [c for c in cycles if c["station"] == name]
        stations.append({
            "name": name, "ip": st.get("ip"),
            "cyl_count": len(cyls_map.get(name, [])),
            "cycles": cyc, "stats": summarize([c["dur"] for c in cyc]),
        })
    all_stats = summarize([c["dur"] for c in cycles])
    all_waits = summarize([c["gap"] for c in cycles if c["gap"] is not None])
    if cycles:
        span_hours_all = max((cycles[-1]["fall"] - cycles[0]["rise"]) / 3600000.0, 1e-9)
        per_hour_all = len(cycles) / span_hours_all if span_hours_all >= 1 else len(cycles)
    else:
        per_hour_all = None

    # 报警统计（保留期全量）
    events_all, baseline_all = logstore.load_since(0)
    alarm_stats = collect_alarm_stats(cfg, events_all, baseline_all)
    alarm_total_cnt = sum(a["count"] for a in alarm_stats)
    alarm_active_cnt = sum(1 for a in alarm_stats if a["active"])
    # 分站 OEE（今日，与页面顶部整线 OEE 同口径）
    work_sec = compute_runtime_seconds_today(cfg, events_all, baseline_all)
    line_cfg = cfg.get("line") if isinstance(cfg.get("line"), dict) else {}
    try:
        ideal = float(line_cfg.get("idealCycleSec") or 360)
    except Exception:
        ideal = 360.0
    try:
        yield_pct = float(line_cfg.get("yieldPct") if line_cfg.get("yieldPct") is not None else 100)
    except Exception:
        yield_pct = 100.0
    theo = (work_sec / ideal) if ideal > 0 else 0.0
    st_out_today = station_today_outputs(cycles)

    def oee_of(out):
        return (out / theo) * (yield_pct / 100.0) * 100.0 if theo >= 1 else None

    oee_map = {}
    for s in stations:
        oee_map[s["name"]] = oee_of(st_out_today.get(s["name"], 0))

    wb = Workbook()

    # ================= Sheet 1 总览 =================
    ws = wb.active
    ws.title = "总览"
    ws["A1"] = "CT 节拍统计报表"
    ws["A1"].font = TITLE_FONT
    r = 3
    r = put_kv(ws, r, "生成时间", f"{now:%Y-%m-%d %H:%M:%S}")
    r = put_kv(ws, r, "数据来源", f"日志目录 {logstore.dir}（保留期全量）")
    if cycles:
        r = put_kv(ws, r, "数据时间范围", f"{_fmt_ts(cycles[0]['rise'])} ~ {_fmt_ts(cycles[-1]['fall'])}")
    else:
        r = put_kv(ws, r, "数据时间范围", "无有效周期")
    r = put_kv(ws, r, "周期定义", "工作 = 工作通道 TRUE 且 等待通道 FALSE；等待通道 TRUE（不管工作通道是否为 TRUE）或 双 OFF 均算等待。一个完整工作段用时（秒）= 1 个周期；每完成一次 = 生产 1 件")
    r = put_kv(ws, r, "产量定义", "每完成一个完整工作段记为 1 件（= 有效周期数）")
    r = put_kv(ws, r, "等待时间定义", "上一次工作段结束 → 下一次工作段开始的间隔（= 等待时段：等待通道 TRUE 或双 OFF，秒）；首次开始无等待")
    r = put_kv(ws, r, "过滤规则", f"工作段用时 < {min_sec}s 或 上次结束→本次开始 < {min_sec}s 的周期不计入")
    breaks_list = cfg.get("breaks") if isinstance(cfg.get("breaks"), list) else DEFAULT_BREAKS
    break_text = ", ".join(
        (f"{b}" if isinstance(b, str) else f"{b.get('start', '')}-{b.get('end', '')}")
        for b in breaks_list) or "无"
    r = put_kv(ws, r, "休息时段", f"{break_text}（每日固定）+ 关灯休息（运行时长信号=FALSE 时段）；周期用时/等待时间/统计均已扣除与休息重叠的部分")

    r += 1
    ws.cell(row=r, column=1, value="全厂汇总").font = SECTION_FONT
    r += 1
    r = put_header(ws, r, ["指标", "数值"])
    full_rows = [
        ("站点数", len(stations)),
        ("通道组数", sum(s["cyl_count"] for s in stations)),
        ("总产量(件)", all_stats["n"]),
        ("平均每小时产量(件/h)", per_hour_all),
        ("有效周期数", all_stats["n"]),
        ("平均(s)", all_stats["mean"]),
        ("中位(s)", all_stats["median"]),
        ("P90(s)", all_stats["p90"]),
        ("P95(s)", all_stats["p95"]),
        ("最大(s)", all_stats["max"]),
        ("最小(s)", all_stats["min"]),
        ("标准差(s)", all_stats["stdev"]),
        ("等待次数", all_waits["n"]),
        ("等待平均(s)", all_waits["mean"]),
        ("等待中位(s)", all_waits["median"]),
        ("等待P90(s)", all_waits["p90"]),
        ("等待P95(s)", all_waits["p95"]),
        ("等待最大(s)", all_waits["max"]),
        ("等待最小(s)", all_waits["min"]),
        ("报警触发次数(次)", alarm_total_cnt),
        ("当前报警中(个)", alarm_active_cnt),
    ]
    for k, v in full_rows:
        r = put_row(ws, r, [k, v])

    # 站点汇总表
    r += 1
    ws.cell(row=r, column=1, value="站点汇总（按平均用时降序，前 3 名高亮）").font = SECTION_FONT
    r += 1
    sum_headers = ["排名", "站点", "IP", "通道组数", "产量(件)", "平均(s)", "中位(s)", "P90(s)", "P95(s)",
                   "最大(s)", "最小(s)", "标准差(s)", "每小时平均产量(件)", "等待平均(s)", "等待最大(s)", "分站OEE(%)"]
    sum_hdr_row = r
    r = put_header(ws, r, sum_headers)
    ranked = sorted(stations, key=lambda s: (s["stats"]["mean"] is None, -(s["stats"]["mean"] or 0)))
    for rank, s in enumerate(ranked, 1):
        stt = s["stats"]
        cyc = s["cycles"]
        if cyc:
            span_h = max((cyc[-1]["fall"] - cyc[0]["rise"]) / 3600000.0, 1e-9)
            per_hour = stt["n"] / span_h if span_h >= 1 else stt["n"]
        else:
            per_hour = None
        wstt = summarize([c["gap"] for c in cyc if c["gap"] is not None])
        vals = [rank, s["name"], s["ip"], s["cyl_count"], stt["n"], stt["mean"], stt["median"],
                stt["p90"], stt["p95"], stt["max"], stt["min"], stt["stdev"], per_hour,
                wstt["mean"], wstt["max"],
                (round(oee_map[s["name"]], 2) if oee_map.get(s["name"]) is not None else None)]
        r = put_row(ws, r, vals)
        if rank <= 3:
            for col in range(1, len(sum_headers) + 1):
                ws.cell(row=r - 1, column=col).fill = TOP_FILL
    sum_last_row = r - 1

    # 各站平均用时柱状图（单系列：去掉图例，类目标签=站名放在柱子下方）
    chart = BarChart()
    chart.type = "col"
    chart.title = "各站平均用时(s)"
    chart.y_axis.title = "秒"
    chart.x_axis.title = "站点"
    chart.legend = None
    chart.x_axis.delete = False
    chart.y_axis.delete = False
    chart.x_axis.tickLblPos = "low"
    if sum_last_row > sum_hdr_row:
        data = Reference(ws, min_col=6, min_row=sum_hdr_row, max_row=sum_last_row)
        cats = Reference(ws, min_col=2, min_row=sum_hdr_row + 1, max_row=sum_last_row)
        chart.add_data(data, titles_from_data=True)
        chart.set_categories(cats)
        chart.height = 9
        chart.width = 18
        ws.add_chart(chart, "O3")

    # 全厂每小时产量
    r += 1
    ws.cell(row=r, column=1, value="全厂每小时周期数 / 平均用时").font = SECTION_FONT
    r += 1
    hr_hdr_row = r
    r = put_header(ws, r, ["小时", "产量(件)", "平均(s)"])
    hours = defaultdict(list)
    for c in cycles:
        hours[_hour_key(c["rise"])].append(c["dur"])
    for h in sorted(hours.keys()):
        dur_list = hours[h]
        r = put_row(ws, r, [h, len(dur_list), sum(dur_list) / len(dur_list)])
    hr_last_row = r - 1
    if hr_last_row > hr_hdr_row:
        lc = LineChart()
        lc.title = "全厂每小时周期数"
        lc.y_axis.title = "周期数"
        lc.x_axis.title = "小时"
        lc.legend = None
        lc.x_axis.delete = False
        lc.y_axis.delete = False
        lc.x_axis.tickLblPos = "low"
        data = Reference(ws, min_col=2, min_row=hr_hdr_row, max_row=hr_last_row)
        cats = Reference(ws, min_col=1, min_row=hr_hdr_row + 1, max_row=hr_last_row)
        lc.add_data(data, titles_from_data=True)
        lc.set_categories(cats)
        lc.height = 8
        lc.width = 18
        ws.add_chart(lc, "O25")

    set_widths(ws, [22, 16, 16, 9, 9, 9, 9, 9, 9, 9, 9, 10, 18, 12, 12, 12])
    ws.freeze_panes = "A2"

    # ================= Sheet 2 通道统计明细 =================
    ws2 = wb.create_sheet("通道统计明细")
    h2 = ["站点", "通道", "变量名", "周期数", "平均(s)", "中位(s)", "P90(s)", "P95(s)", "P99(s)",
          "最大(s)", "最小(s)", "极差(s)", "标准差(s)", "最近一次(s)", "最近一次时间",
          "最长一次时间", "最短一次时间", "超2×中位次数", "等待次数", "等待平均(s)", "等待最大(s)"]
    r = 1
    r = put_header(ws2, r, h2)
    by_cyl = defaultdict(list)
    for c in cycles:
        by_cyl[(c["station"], c["idx"], c["label"], c["var"])].append(c)
    st_order = {st.get("name"): i for i, st in enumerate(cfg.get("stations", []))}
    for key in sorted(by_cyl.keys(), key=lambda k: (st_order.get(k[0], 999), k[1])):
        station, idx, label, var = key
        cyc = sorted(by_cyl[key], key=lambda c: c["rise"])
        stt = summarize([c["dur"] for c in cyc])
        last_c = max(cyc, key=lambda c: c["fall"])
        max_c = max(cyc, key=lambda c: c["dur"])
        min_c = min(cyc, key=lambda c: c["dur"])
        outliers = sum(1 for c in cyc if stt["median"] is not None and c["dur"] > 2 * stt["median"])
        wstt = summarize([c["gap"] for c in cyc if c["gap"] is not None])
        r = put_row(ws2, r, [
            station, label, var, stt["n"], stt["mean"], stt["median"], stt["p90"], stt["p95"], stt["p99"],
            stt["max"], stt["min"], stt["range"], stt["stdev"],
            last_c["dur"], _fmt_ts(last_c["fall"]), _fmt_ts(max_c["fall"]), _fmt_ts(min_c["fall"]), outliers,
            wstt["n"], wstt["mean"], wstt["max"],
        ])
    set_widths(ws2, [8, 14, 30, 8, 9, 9, 9, 9, 9, 9, 9, 9, 10, 11, 23, 23, 23, 13, 9, 11, 11])
    ws2.freeze_panes = "A2"
    ws2.auto_filter.ref = f"A1:{get_column_letter(len(h2))}{max(r - 1, 1)}"

    # ================= Sheet 产量统计 =================
    ws_p = wb.create_sheet("产量统计")
    names_all = [s["name"] for s in stations]
    r = 1
    ws_p.cell(row=r, column=1, value="产量统计（每完成一个完整工作段 = 1 件）").font = SECTION_FONT
    r += 1
    day_mat = defaultdict(lambda: defaultdict(int))
    for c in cycles:
        dkey = datetime.fromtimestamp(c["fall"] / 1000.0).strftime("%Y-%m-%d")
        day_mat[dkey][c["station"]] += 1
    day_keys = sorted(day_mat.keys())
    hdr_p = ["日期"] + names_all + ["合计"]
    hdr_row_p = r
    r = put_header(ws_p, r, hdr_p)
    for dkey in day_keys:
        row_vals = [dkey] + [day_mat[dkey].get(n, 0) for n in names_all]
        row_vals.append(sum(row_vals[1:]))
        r = put_row(ws_p, r, row_vals, numfmt=None)
    tot_vals = ["合计"] + [sum(day_mat[d].get(n, 0) for d in day_keys) for n in names_all]
    tot_vals.append(sum(tot_vals[1:]))
    tot_row = r
    r = put_row(ws_p, r, tot_vals, numfmt=None)
    for col in range(1, len(hdr_p) + 1):
        ws_p.cell(row=tot_row, column=col).font = Font(bold=True)
    set_widths(ws_p, [13] + [8] * len(names_all) + [9])
    if day_keys:
        bc = BarChart()
        bc.type = "col"
        bc.title = "各站产量(件)"
        bc.y_axis.title = "件"
        bc.x_axis.title = "站点"
        bc.legend = None
        bc.x_axis.delete = False
        bc.y_axis.delete = False
        bc.x_axis.tickLblPos = "low"
        data = Reference(ws_p, min_col=2, min_row=tot_row, max_col=len(names_all) + 1, max_row=tot_row)
        # 类目标签 = 表头行的站名（柱子下方），不能引用合计行的数字
        cats = Reference(ws_p, min_col=2, min_row=hdr_row_p, max_col=len(names_all) + 1, max_row=hdr_row_p)
        bc.add_data(data, titles_from_data=False)
        bc.set_categories(cats)
        bc.height = 9
        bc.width = 18
        ws_p.add_chart(bc, "A" + str(r + 2))

    # ================= Sheet 等待时间统计 =================
    ws_w = wb.create_sheet("等待时间统计")
    r = 1
    ws_w.cell(row=r, column=1, value="等待时间统计（非工作时段：上一次工作结束 → 下一次开始，秒；等待通道 TRUE 或双 OFF 均算等待）").font = SECTION_FONT
    r += 1
    h_w = ["站点", "通道", "变量名", "等待次数", "平均(s)", "中位(s)", "P90(s)", "P95(s)",
           "最大(s)", "最小(s)", "标准差(s)", "最近一次等待(s)", "最近一次等待开始(结束时间)"]
    r = put_header(ws_w, r, h_w)
    for key in sorted(by_cyl.keys(), key=lambda k: (st_order.get(k[0], 999), k[1])):
        station, idx, label, var = key
        cyc = sorted(by_cyl[key], key=lambda c: c["rise"])
        waits = [c for c in cyc if c["gap"] is not None]
        wstt = summarize([c["gap"] for c in waits])
        if waits:
            last_w = waits[-1]
            w_start = _fmt_ts(last_w["rise"] - int(round(last_w["gap"] * 1000)))
            last_gap = last_w["gap"]
        else:
            w_start, last_gap = "", None
        r = put_row(ws_w, r, [
            station, label, var, wstt["n"], wstt["mean"], wstt["median"], wstt["p90"], wstt["p95"],
            wstt["max"], wstt["min"], wstt["stdev"], last_gap, w_start,
        ])
    r += 1
    ws_w.cell(row=r, column=1, value="站点等待汇总").font = SECTION_FONT
    r += 1
    h_ws = ["站点", "等待次数", "平均(s)", "中位(s)", "P90(s)", "P95(s)", "最大(s)", "最小(s)", "标准差(s)"]
    r = put_header(ws_w, r, h_ws)
    for s in stations:
        waits = [c["gap"] for c in s["cycles"] if c["gap"] is not None]
        wstt = summarize(waits)
        r = put_row(ws_w, r, [s["name"], wstt["n"], wstt["mean"], wstt["median"], wstt["p90"],
                              wstt["p95"], wstt["max"], wstt["min"], wstt["stdev"]])
    set_widths(ws_w, [9, 14, 30, 10, 9, 9, 9, 9, 9, 9, 10, 15, 24])

    # ================= Sheet 分站OEE =================
    ws_o = wb.create_sheet("分站OEE")
    r = 1
    ws_o.cell(row=r, column=1, value="分站 OEE（今日）").font = SECTION_FONT
    r += 1
    r = put_kv(ws_o, r, "计算公式",
               f"分站OEE = 站当日产量 ÷ (运行时长 ÷ 理论节拍 {ideal:g}s) × 良率 {yield_pct:g}%；"
               "站当日产量 = 该站各通道当日完成周期数取最大（与页面一致）")
    r = put_kv(ws_o, r, "今日运行时长", f"{work_sec:.1f} 秒（{work_sec / 3600.0:.2f} 小时）")
    r = put_kv(ws_o, r, "今日理论产能", f"{theo:.2f} 件")
    r += 1
    h_o = ["排名", "站点", "产量(件)", "理论产能(件)", "OEE(%)"]
    oee_rows = [(s["name"], st_out_today.get(s["name"], 0), oee_map[s["name"]]) for s in stations]
    oee_rows.sort(key=lambda x: (-1.0 if x[2] is None else x[2]), reverse=True)
    hdr_o_row = r
    r = put_header(ws_o, r, h_o)
    for i, (nm, out_today, oee) in enumerate(oee_rows, 1):
        r = put_row(ws_o, r, [i, nm, out_today, round(theo, 2),
                              (round(oee, 2) if oee is not None else None)])
    last_o = r - 1
    set_widths(ws_o, [8, 14, 12, 14, 12])
    if theo >= 1 and last_o > hdr_o_row:
        bc = BarChart()
        bc.type = "col"
        bc.title = "分站OEE(%)"
        bc.y_axis.title = "OEE(%)"
        bc.x_axis.title = "站点"
        bc.legend = None
        bc.x_axis.delete = False
        bc.y_axis.delete = False
        bc.x_axis.tickLblPos = "low"
        data = Reference(ws_o, min_col=5, min_row=hdr_o_row, max_row=last_o)
        cats = Reference(ws_o, min_col=2, min_row=hdr_o_row + 1, max_row=last_o)
        bc.add_data(data, titles_from_data=True)
        bc.set_categories(cats)
        bc.height = 9
        bc.width = 18
        ws_o.add_chart(bc, "G3")

    # ================= Sheet 3 周期明细 =================
    ws3 = wb.create_sheet("周期明细")
    h3 = ["序号", "站点", "通道", "变量名", "开始时间", "结束时间", "用时(s)", "距上次结束(s)", "日期", "小时"]
    r = 1
    r = put_header(ws3, r, h3)
    for i, c in enumerate(cycles, 1):
        dt_r = datetime.fromtimestamp(c["rise"] / 1000.0)
        r = put_row(ws3, r, [
            i, c["station"], c["label"], c["var"],
            _fmt_ts(c["rise"]), _fmt_ts(c["fall"]), c["dur"],
            c["gap"] if c["gap"] is not None else "",
            dt_r.strftime("%Y-%m-%d"), dt_r.strftime("%H:00"),
        ])
    set_widths(ws3, [7, 8, 14, 30, 23, 23, 10, 13, 12, 8])
    ws3.freeze_panes = "A2"
    ws3.auto_filter.ref = f"A1:{get_column_letter(len(h3))}{max(r - 1, 1)}"

    # ================= Sheet 4 用时分布直方图 =================
    ws4 = wb.create_sheet("用时分布")
    max_dur = max((c["dur"] for c in cycles), default=0)
    if max_dur <= 10:
        bw = 0.5
    elif max_dur <= 30:
        bw = 1.0
    elif max_dur <= 120:
        bw = 5.0
    else:
        bw = 10.0
    nb = int(max_dur // bw) + 1 if max_dur > 0 else 1
    st_names = [s["name"] for s in stations]
    h4 = ["用时区间(s)"] + st_names
    r = 1
    r = put_header(ws4, r, h4)
    counts = [[0] * len(st_names) for _ in range(nb)]
    st_idx = {n: i for i, n in enumerate(st_names)}
    for c in cycles:
        b = min(int(c["dur"] // bw), nb - 1)
        counts[b][st_idx[c["station"]]] += 1
    for b in range(nb):
        label = f"{b * bw:.1f}-{(b + 1) * bw:.1f}"
        r = put_row(ws4, r, [label] + counts[b], numfmt=None)
    hist_last = r - 1
    if cycles:
        bc = BarChart()
        bc.type = "col"
        bc.grouping = "stacked"
        bc.overlap = 100
        bc.title = f"各站周期用时分布（桶宽 {bw}s，堆叠）"
        bc.y_axis.title = "次数"
        bc.x_axis.title = "用时(s)"
        bc.legend.position = "b"
        bc.x_axis.delete = False
        bc.y_axis.delete = False
        bc.x_axis.tickLblPos = "low"
        data = Reference(ws4, min_col=2, min_row=1, max_col=len(st_names) + 1, max_row=hist_last)
        cats = Reference(ws4, min_col=1, min_row=2, max_row=hist_last)
        bc.add_data(data, titles_from_data=True)
        bc.set_categories(cats)
        bc.height = 10
        bc.width = 24
        ws4.add_chart(bc, "A" + str(hist_last + 3))
    set_widths(ws4, [14] + [8] * len(st_names))

    # ================= Sheet 5 时段趋势 =================
    ws5 = wb.create_sheet("时段趋势")
    hour_set = sorted(set(_hour_key(c["rise"]) for c in cycles))
    h5 = ["小时"] + st_names
    # 每小时平均用时
    r = 1
    ws5.cell(row=r, column=1, value="各站每小时平均用时(s)").font = SECTION_FONT
    r += 1
    mean_hdr = r
    r = put_header(ws5, r, h5)
    mean_vals = defaultdict(list)
    cnt_vals = defaultdict(int)
    for c in cycles:
        mean_vals[(c["station"], _hour_key(c["rise"]))].append(c["dur"])
        cnt_vals[(c["station"], _hour_key(c["rise"]))] += 1
    for h in hour_set:
        row_vals = [h]
        for n in st_names:
            lst = mean_vals.get((n, h))
            row_vals.append(sum(lst) / len(lst) if lst else None)
        r = put_row(ws5, r, row_vals)
    mean_last = r - 1
    if hour_set:
        lc = LineChart()
        lc.title = "各站每小时平均用时(s)"
        lc.y_axis.title = "秒"
        lc.x_axis.title = "小时"
        lc.legend.position = "b"
        lc.x_axis.delete = False
        lc.y_axis.delete = False
        lc.x_axis.tickLblPos = "low"
        data = Reference(ws5, min_col=2, min_row=mean_hdr, max_col=len(st_names) + 1, max_row=mean_last)
        cats = Reference(ws5, min_col=1, min_row=mean_hdr + 1, max_row=mean_last)
        lc.add_data(data, titles_from_data=True)
        lc.set_categories(cats)
        lc.height = 10
        lc.width = 24
        ws5.add_chart(lc, "A" + str(mean_last + 3))
    # 每小时次数
    r = mean_last + 27
    ws5.cell(row=r, column=1, value="各站每小时周期数").font = SECTION_FONT
    r += 1
    r = put_header(ws5, r, h5)
    for h in hour_set:
        row_vals = [h] + [cnt_vals.get((n, h), 0) for n in st_names]
        r = put_row(ws5, r, row_vals, numfmt=None)
    set_widths(ws5, [16] + [8] * len(st_names))

    # ================= Sheet 报警统计 =================
    ws_a = wb.create_sheet("报警统计")
    r = 1
    ws_a.cell(row=r, column=1, value="报警统计（保留期全量日志）").font = TITLE_FONT
    r += 2
    r = put_kv(ws_a, r, "报警口径",
               "报警通道（type=alarm）为 1 表示报警中；触发次数 = 0→1 上升沿次数；"
               "累计时长 = 报警持续秒数；日志结束时仍为 1 的报警持续到报表生成时刻")
    r = put_kv(ws_a, r, "报警变量数", len(alarm_stats))
    r = put_kv(ws_a, r, "有触发报警变量数", sum(1 for a in alarm_stats if a["count"] > 0 or a["dur_sec"] > 0))
    r = put_kv(ws_a, r, "总触发次数", alarm_total_cnt)
    r = put_kv(ws_a, r, "当前报警中(个)", alarm_active_cnt)
    r += 1

    # 分站报警汇总
    ws_a.cell(row=r, column=1, value="分站报警汇总").font = SECTION_FONT
    r += 1
    r = put_header(ws_a, r, ["站点", "报警变量数", "触发次数", "累计时长(s)", "最长持续(s)", "当前报警中"])
    st_alarm = []
    for st in cfg.get("stations", []):
        sname = st.get("name")
        items = [a for a in alarm_stats if a["station"] == sname]
        if not items:
            continue
        st_alarm.append({
            "name": sname, "nch": len(items),
            "count": sum(a["count"] for a in items),
            "dur_sec": sum(a["dur_sec"] for a in items),
            "max_sec": max((a["max_sec"] for a in items if a["max_sec"] is not None), default=None),
            "active": sum(1 for a in items if a["active"]),
        })
    st_alarm.sort(key=lambda x: (-x["count"], -x["dur_sec"], x["name"]))
    hdr_a_st = r
    for x in st_alarm:
        r = put_row(ws_a, r, [
            x["name"], x["nch"], x["count"], round(x["dur_sec"], 1),
            (round(x["max_sec"], 1) if x["max_sec"] is not None else None), x["active"],
        ], numfmt="0.0")
    last_a_st = r - 1
    r += 1

    # 报警变量明细（全部报警通道，按触发次数降序）
    ws_a.cell(row=r, column=1, value="报警变量明细").font = SECTION_FONT
    r += 1
    r = put_header(ws_a, r, ["排名", "站点", "报警名", "GVL 变量名", "通道id", "触发次数",
                             "累计时长(s)", "平均持续(s)", "最长持续(s)", "最近触发时间", "当前状态"])
    sorted_alarms = sorted(
        alarm_stats,
        key=lambda a: (-a["count"], -a["dur_sec"], a["station"] or "", a["id"] or ""))
    for i, a in enumerate(sorted_alarms, 1):
        r = put_row(ws_a, r, [
            i, a["station"], a["label"], a["var"], a["id"], a["count"],
            round(a["dur_sec"], 1),
            (round(a["mean_sec"], 1) if a["mean_sec"] is not None else None),
            (round(a["max_sec"], 1) if a["max_sec"] is not None else None),
            (_fmt_ts(a["last_trig"]) if a["last_trig"] is not None else ""),
            "报警中" if a["active"] else "正常",
        ], numfmt="0.0")
    r += 1

    # 报警事件明细
    ws_a.cell(row=r, column=1, value="报警事件明细").font = SECTION_FONT
    r += 1
    r = put_header(ws_a, r, ["序号", "站点", "报警名", "GVL 变量名", "开始时间", "结束时间",
                             "持续时长(s)", "是否进行中"])
    all_spans = []
    for a in alarm_stats:
        for sp in a["spans"]:
            all_spans.append((sp["s"], sp["e"], a, sp))
    all_spans.sort(key=lambda x: (x[0], x[2]["station"] or "", x[2]["id"] or ""))
    for i, (s_ms, e_ms, a, sp) in enumerate(all_spans, 1):
        r = put_row(ws_a, r, [
            i, a["station"], a["label"], a["var"],
            _fmt_ts(s_ms), _fmt_ts(e_ms),
            round(max(0.0, (e_ms - s_ms) / 1000.0), 1),
            "进行中" if sp["active"] else "已结束",
        ], numfmt="0.0")
    r += 1

    # 按小时报警汇总（保留期全量）：触发次数记在触发时刻所在小时；累计时长按与小时区间重叠切分
    ws_a.cell(row=r, column=1, value="按小时报警汇总（保留期全量）").font = SECTION_FONT
    r += 1
    r = put_header(ws_a, r, ["小时", "整线报警触发次数", "累计时长(s)"])
    hourly_cnt = defaultdict(int)
    hourly_dur = defaultdict(float)
    for a in alarm_stats:
        for sp in a["spans"]:
            s_ms, e_ms = sp["s"], sp["e"]
            if sp["triggered"]:
                hourly_cnt[_hour_key(s_ms)] += 1
            t = s_ms
            while t < e_ms:
                dt = datetime.fromtimestamp(t / 1000.0).replace(minute=0, second=0, microsecond=0)
                seg_end = min(e_ms, int(dt.timestamp() * 1000) + 3600000)
                if seg_end <= t:
                    break
                hourly_dur[_hour_key(t)] += (seg_end - t) / 1000.0
                t = seg_end
    hour_keys = sorted(k for k in (set(hourly_cnt) | set(hourly_dur))
                       if hourly_cnt.get(k, 0) > 0 or hourly_dur.get(k, 0.0) > 0)
    for hk in hour_keys:
        r = put_row(ws_a, r, [hk, hourly_cnt.get(hk, 0), round(hourly_dur.get(hk, 0.0), 1)], numfmt="0.0")
    if hour_keys:
        r = put_row(ws_a, r, [
            "合计",
            sum(hourly_cnt.get(k, 0) for k in hour_keys),
            round(sum(hourly_dur.get(k, 0.0) for k in hour_keys), 1),
        ], numfmt="0.0")
    set_widths(ws_a, [16, 10, 26, 34, 16, 10, 12, 12, 12, 23, 10])
    ws_a.auto_filter.ref = None
    if st_alarm and any(x["count"] > 0 for x in st_alarm) and last_a_st > hdr_a_st:
        bc = BarChart()
        bc.type = "col"
        bc.title = "分站报警触发次数"
        bc.y_axis.title = "次数"
        bc.x_axis.title = "站点"
        bc.legend = None
        bc.x_axis.delete = False
        bc.y_axis.delete = False
        bc.x_axis.tickLblPos = "low"
        data = Reference(ws_a, min_col=3, min_row=hdr_a_st, max_row=last_a_st)
        cats = Reference(ws_a, min_col=1, min_row=hdr_a_st + 1, max_row=last_a_st)
        bc.add_data(data, titles_from_data=True)
        bc.set_categories(cats)
        bc.height = 9
        bc.width = 18
        ws_a.add_chart(bc, "L3")

    # ================= Sheet 6 口径与配置 =================
    ws6 = wb.create_sheet("口径与配置")
    ws6.cell(row=1, column=1, value="站点通道映射").font = SECTION_FONT
    r = put_header(ws6, 2, ["站点", "IP", "通道", "变量名", "成员信号", "工作角色"])
    for st in cfg.get("stations", []):
        for ch in st.get("channels", []):
            role_txt = {"start": "工作", "end": "等待"}.get(_work_role(ch), "无")
            r = put_row(ws6, r, [
                st.get("name"), st.get("ip"), ch.get("label") or "", ch.get("var") or "",
                ch.get("member") or "", role_txt,
            ], numfmt=None)
    r += 1
    rt = cfg.get("runtime")
    if isinstance(rt, dict) and rt.get("var"):
        ws6.cell(row=r, column=1, value="运行时长统计信号（顶层 runtime 配置，不在站点通道内）").font = SECTION_FONT
        r += 1
        r = put_header(ws6, r, ["站点", "IP", "变量名", "成员", "通道id"])
        r = put_row(ws6, r, [rt.get("station", ""), rt.get("ip", ""), rt.get("var", ""),
                             rt.get("member", ""), rt.get("id", "runtime")], numfmt=None)
        r += 1
    ws6.cell(row=r, column=1, value="配置快照(config.json)").font = SECTION_FONT
    r += 1
    snap = json.dumps(cfg, ensure_ascii=False, indent=2)
    ws6.cell(row=r, column=1, value=snap).alignment = Alignment(wrap_text=True, vertical="top")
    r += max(1, snap.count("\n") + 2)
    ws6.cell(row=r, column=1, value="日志文件清单").font = SECTION_FONT
    r += 1
    r = put_header(ws6, r, ["文件名", "大小(KB)"])
    try:
        for f in sorted(logstore.dir.glob("events-*.log")):
            r = put_row(ws6, r, [f.name, round(f.stat().st_size / 1024.0, 1)], numfmt="0.0")
    except Exception:
        pass
    set_widths(ws6, [36, 16, 14, 34, 12, 10])

    return wb


def build_report(cfg, logstore):
    """生成报表字节流。返回 (xlsx_bytes, filename)。需要 openpyxl。"""
    import openpyxl  # noqa: F401  (缺失时把 ImportError 抛给调用方)
    cycles = collect_cycles(cfg, logstore)
    wb = build_workbook(cfg, cycles, logstore)
    buf = io.BytesIO()
    wb.save(buf)
    filename = f"CT统计报表_{datetime.now():%Y%m%d_%H%M%S}.xlsx"
    return buf.getvalue(), filename
