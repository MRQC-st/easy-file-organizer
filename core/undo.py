"""撤销系统 —— 操作日志式：先记录变更计划 → 执行 → 可回滚。

每个 Op = 一组 (old_path, new_path) 变更对 + 反向动作。
撤销时按记录逆序还原。环形日志默认保留最近 50 步，每步内含任意多条变更对。
"""

import os
import shutil
from collections import deque


# 反向动作类型
ACT_RENAME = "rename"          # new -> old 还原名
ACT_DELETE_CREATED = "delete"  # 执行时新建的文件/文件夹 -> 撤销时删除
ACT_RESTORE_DELETED = "restore"  # 执行时删除的内容 -> 撤销时从备份还原


class UndoOp:
    """一步可撤销操作。"""
    def __init__(self, desc, action=ACT_RENAME, pairs=None, backups=None):
        self.desc = desc
        self.action = action          # rename | delete | restore
        self.pairs = pairs or []      # [(old_path, new_path), ...]
        self.backups = backups or []  # [(orig_path, backup_path), ...] restore 用

    def undo(self):
        """执行回滚，返回成功还原的条数。抛出首个异常前的部分会尽力完成。"""
        count = 0
        errors = []
        if self.action == ACT_RENAME:
            for old, new in self.pairs:
                try:
                    if os.path.exists(new):
                        os.rename(new, old)
                        count += 1
                except OSError as e:
                    errors.append(f"{new}: {e}")
        elif self.action == ACT_DELETE_CREATED:
            for _, path in self.pairs:
                try:
                    if os.path.isdir(path) and not os.path.islink(path):
                        shutil.rmtree(path)
                    elif os.path.exists(path):
                        os.remove(path)
                    count += 1
                except OSError as e:
                    errors.append(f"{path}: {e}")
        elif self.action == ACT_RESTORE_DELETED:
            for orig, backup in self.backups:
                try:
                    if os.path.exists(backup):
                        # 若原位已被新文件占用，先让位
                        if os.path.exists(orig):
                            os.remove(orig)
                        shutil.move(backup, orig)
                        count += 1
                except OSError as e:
                    errors.append(f"{orig}: {e}")
        if errors:
            raise OSError("部分撤销失败: " + "; ".join(errors[:5]))
        return count


class UndoManager:
    """应用级撤销管理器，环形保留最近 max_steps 步（≥5）。"""

    def __init__(self, max_steps=50):
        self._ops = deque(maxlen=max(5, max_steps))
        self._listeners = []

    def record(self, op):
        """记录一步操作（执行成功后调用）。"""
        self._ops.append(op)
        self._notify("record", op)

    def can_undo(self):
        return len(self._ops) > 0

    def undo_last(self):
        """撤销最近一步，返回 (描述, 还原条数)。栈空返回 (None, 0)。"""
        if not self._ops:
            return None, 0
        op = self._ops.pop()
        count = op.undo()
        self._notify("undo", op)
        return op.desc, count

    def describe_stack(self):
        return [(op.desc, op.action, len(op.pairs) or len(op.backups))
                for op in self._ops]

    def add_listener(self, fn):
        """fn(event, op) — 供 UI 同步刷新按钮状态。"""
        self._listeners.append(fn)

    def _notify(self, event, op):
        for fn in self._listeners:
            try:
                fn(event, op)
            except Exception:
                pass

    def clear(self):
        self._ops.clear()
