# -*- coding: utf-8 -*-
"""自测：重启后基准状态补发事件（A1 一直显示落下的 bug 回归测试）

场景：日志中 A1 最后一条事件是 0（落下），之后重启把 baseline 写成了 1（升起，未记事件）。
重启后 Recorder 必须按"最后事件值 0"做种子，读到实际 1 时补发上升沿事件。
"""
import asyncio
import sys
import tempfile
from datetime import datetime, timedelta
from pathlib import Path

APP = Path(__file__).resolve().parent.parent / "app"
sys.path.insert(0, str(APP))

import ct_monitor as cm  # noqa: E402

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")


async def main():
    tmp = Path(tempfile.mkdtemp(prefix="ct_test_restart_"))
    log = cm.LogStore(tmp, 2, lambda: {})
    base = datetime.now().replace(microsecond=0)
    log.write_event(base, "A1.lift1_up", 1)
    log.write_event(base + timedelta(seconds=5), "A1.lift1_up", 0)
    log.write_event(base + timedelta(seconds=5), "A1.lift1_dn", 1)
    # 模拟之前某次重启写入的 baseline 注释（升起但不产生事件）——不能干扰种子
    with open(next(tmp.glob("events-*.log")), "a", encoding="utf-8") as fh:
        fh.write("# baseline A1.lift1_up 1\n# baseline A1.lift1_dn 0\n")

    # 模拟服务重启：新 LogStore + 新 Recorder
    log2 = cm.LogStore(tmp, 2, lambda: {})
    hub = cm.Hub()
    rec = cm.Recorder(log2, hub, 0)
    assert rec.states.get("A1.lift1_up") == 0, rec.states
    assert rec.states.get("A1.lift1_dn") == 1, rec.states

    # 重启后 OPC UA 读到实际值：已升起（up=1, dn=0）→ 应补发两条边沿事件
    rec.set_initial("A1.lift1_up", 1)
    rec.set_initial("A1.lift1_dn", 0)
    assert rec.states["A1.lift1_up"] == 1 and rec.states["A1.lift1_dn"] == 0
    print("补发事件:", hub._pending)
    assert len(hub._pending) == 2

    # 相同值不应重复发事件（周期对账依赖这一点）
    rec.set_initial("A1.lift1_up", 1)
    rec.set_initial("A1.lift1_dn", 0)
    assert len(hub._pending) == 2

    if log2._fh:
        log2._fh.flush()
    lines = next(tmp.glob("events-*.log")).read_text(encoding="utf-8").strip().splitlines()
    print("日志末尾:", lines[-2:])
    assert lines[-2].split()[2:] == ["A1.lift1_up", "1"]
    assert lines[-1].split()[2:] == ["A1.lift1_dn", "0"]
    print("RESTART-BASELINE TEST OK")


if __name__ == "__main__":
    asyncio.run(main())
