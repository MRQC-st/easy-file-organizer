"""批量任务引擎 —— 逐文件执行、进度回调、可取消、三态汇总、失败明细导出。

 features.registry.run(ctx) 通过 ctx.report / ctx.check_cancel 与引擎交互。
"""

import csv
import os
import threading


STATUS_OK = "成功"
STATUS_FAIL = "失败"
STATUS_SKIP = "跳过"


class CancelledError(RuntimeError):
    pass


class FileResult:
    __slots__ = ("status", "path", "detail")

    def __init__(self, status, path, detail=""):
        self.status = status
        self.path = path
        self.detail = detail


class TaskContext:
    """传给 feature.run(ctx) 的执行上下文。"""
    def __init__(self, paths, params, report=None, cancel_event=None):
        self.paths = paths                 # 待处理路径列表
        self.params = params               # {key: value} 参数表单值
        self._report = report or (lambda r: None)
        self._cancel = cancel_event or threading.Event()
        self.results = []

    def report(self, status, path, detail=""):
        r = FileResult(status, path, detail)
        self.results.append(r)
        self._report(r)
        return r

    def ok(self, path, detail=""):
        return self.report(STATUS_OK, path, detail)

    def fail(self, path, detail=""):
        return self.report(STATUS_FAIL, path, detail)

    def skip(self, path, detail=""):
        return self.report(STATUS_SKIP, path, detail)

    def check_cancel(self):
        if self._cancel.is_set():
            raise CancelledError("用户取消")

    @property
    def cancelled(self):
        return self._cancel.is_set()

    def summary(self):
        ok = sum(1 for r in self.results if r.status == STATUS_OK)
        fail = sum(1 for r in self.results if r.status == STATUS_FAIL)
        skip = sum(1 for r in self.results if r.status == STATUS_SKIP)
        return {"ok": ok, "fail": fail, "skip": skip,
                "total": ok + fail + skip,
                "cancelled": self.cancelled}


def run_task(feature, paths, params, report=None, cancel_event=None):
    """执行一个 feature 的批量任务，返回 (ctx, summary)。"""
    ctx = TaskContext(paths, params, report=report, cancel_event=cancel_event)
    try:
        feature.run(ctx)
    except CancelledError:
        pass  # 取消不视为异常结果，summary.cancelled 标记
    return ctx, ctx.summary()


def export_results(results, path):
    """失败/跳过明细导出 TXT 或 CSV（按扩展名分流）。"""
    rows = [(r.status, r.path, r.detail) for r in results
            if r.status != STATUS_OK]
    ext = os.path.splitext(path)[1].lower()
    if ext == ".csv":
        with open(path, "w", encoding="utf-8-sig", newline="") as f:
            w = csv.writer(f)
            w.writerow(["状态", "路径", "详情"])
            w.writerows(rows)
    else:
        with open(path, "w", encoding="utf-8") as f:
            f.write("状态\t路径\t详情\n")
            for status, p, detail in rows:
                f.write(f"{status}\t{p}\t{detail}\n")
    return len(rows)
