"""core.undo —— 日志式撤销：rename / 删除新建 / 还原删除，≥5 步环形。"""

import os
import shutil

import pytest

from core.undo import UndoManager, UndoOp, ACT_RENAME, ACT_DELETE_CREATED, ACT_RESTORE_DELETED


def test_rename_undo(tmp_path):
    a = tmp_path / "a.txt"
    b = tmp_path / "b.txt"
    a.write_text("1")
    m = UndoManager()
    op = UndoOp("rename a->b", action=ACT_RENAME, pairs=[(str(a), str(b))])
    os.rename(str(a), str(b))
    m.record(op)
    assert m.can_undo()
    desc, n = m.undo_last()
    assert desc == "rename a->b" and n == 1
    assert a.exists() and not b.exists()
    assert not m.can_undo()


def test_delete_created_undo(tmp_path):
    new_dir = tmp_path / "newdir"
    new_dir.mkdir()
    (new_dir / "x.txt").write_text("x")
    f = tmp_path / "f.bin"
    f.write_text("f")
    m = UndoManager()
    op = UndoOp("created stuff", action=ACT_DELETE_CREATED,
                pairs=[("", str(new_dir)), ("", str(f))])
    m.record(op)
    m.undo_last()
    assert not new_dir.exists() and not f.exists()


def test_restore_deleted_undo(tmp_path):
    orig = tmp_path / "orig.txt"
    orig.write_text("data")
    backup = tmp_path / "backup"
    backup.mkdir()
    shutil.move(str(orig), str(backup / "orig.txt"))
    m = UndoManager()
    op = UndoOp("deleted orig", action=ACT_RESTORE_DELETED,
                backups=[(str(orig), str(backup / "orig.txt"))])
    m.record(op)
    _, n = m.undo_last()
    assert n == 1 and orig.exists() and orig.read_text() == "data"


def test_ring_buffer_minimum_five(tmp_path):
    m = UndoManager(max_steps=5)
    for i in range(8):
        m.record(UndoOp(f"op{i}"))
    stack = m.describe_stack()
    assert len(stack) == 5
    # 最旧的三个被丢弃
    assert [d[0] for d in stack] == ["op3", "op4", "op5", "op6", "op7"]


def test_max_steps_below_five_clamped(tmp_path):
    m = UndoManager(max_steps=2)
    for i in range(6):
        m.record(UndoOp(f"op{i}"))
    assert len(m.describe_stack()) == 5  # 至少 5 步


def test_listener_notified(tmp_path):
    events = []
    m = UndoManager()
    m.add_listener(lambda ev, op: events.append(ev))
    op = UndoOp("x", action=ACT_RENAME, pairs=[])
    m.record(op)
    m.undo_last()
    assert events == ["record", "undo"]


def test_partial_failure_raises(tmp_path):
    # undo 时 new -> old；old 是非空目录会让 os.rename 失败
    old_dir = tmp_path / "old"
    old_dir.mkdir()
    (old_dir / "inner.txt").write_text("i")
    new_dir = tmp_path / "new"
    new_dir.mkdir()
    op = UndoOp("bad", action=ACT_RENAME, pairs=[(str(old_dir), str(new_dir))])
    with pytest.raises(OSError):
        op.undo()
    # 失败后 new 仍原样存在（未发生部分破坏）
    assert new_dir.exists()


def test_undo_empty_returns_none(tmp_path):
    m = UndoManager()
    desc, n = m.undo_last()
    assert desc is None and n == 0
