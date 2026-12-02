"""core.task_engine —— 批量执行、三态汇总、取消、结果导出。"""

import os

from core import task_engine as TE
from features import registry as F


def _make_feature(fn, fid="dummy"):
    return F.Feature(id=fid, name="d", category="t", desc="d", run=fn)


def test_summary_three_states():
    def run(ctx):
        ctx.ok(ctx.paths[0], "done")
        ctx.fail(ctx.paths[1], "boom")
        ctx.skip(ctx.paths[2], "noop")
        ctx.check_cancel()
    ctx, s = TE.run_task(_make_feature(run), ["a", "b", "c"], {})
    assert s == {"ok": 1, "fail": 1, "skip": 1, "total": 3, "cancelled": False}
    assert [r.status for r in ctx.results] == [TE.STATUS_OK, TE.STATUS_FAIL, TE.STATUS_SKIP]
    assert ctx.results[1].detail == "boom"


def test_cancel_stops_task():
    ev = TE.threading.Event()
    ev.set()

    def run(ctx):
        ctx.check_cancel()  # 立即抛 CancelledError
        ctx.ok(ctx.paths[0])  # 不会执行
    ctx, s = TE.run_task(_make_feature(run), ["a"], {}, cancel_event=ev)
    assert s["cancelled"] is True and s["total"] == 0


def test_report_callback_fired():
    seen = []
    def run(ctx):
        for p in ctx.paths:
            ctx.ok(p)
    TE.run_task(_make_feature(run), ["a", "b"], {}, report=seen.append)
    assert len(seen) == 2 and all(r.status == TE.STATUS_OK for r in seen)


def test_export_results_txt_and_csv(tmp_path):
    def run(ctx):
        ctx.ok(ctx.paths[0])
        ctx.fail(ctx.paths[1], "boom")
        ctx.skip(ctx.paths[2], "noop")
    ctx, _ = TE.run_task(_make_feature(run), ["a", "b", "c"], {})

    txt = str(tmp_path / "r.txt")
    n = TE.export_results(ctx.results, txt)
    assert n == 2  # 只导失败+跳过
    body = open(txt, encoding="utf-8").read()
    assert "失败" in body and "boom" in body and "成功" not in body

    csv = str(tmp_path / "r.csv")
    TE.export_results(ctx.results, csv)
    lines = open(csv, encoding="utf-8-sig").read().strip().splitlines()
    assert lines[0] == "状态,路径,详情"
    assert len(lines) == 3  # 表头 + 2 行


def test_export_results_only_failures(tmp_path):
    def run(ctx):
        for p in ctx.paths:
            ctx.ok(p)
    ctx, _ = TE.run_task(_make_feature(run), ["a"], {})
    txt = str(tmp_path / "r.txt")
    assert TE.export_results(ctx.results, txt) == 0
    assert open(txt, encoding="utf-8").read().strip() == "状态\t路径\t详情"
