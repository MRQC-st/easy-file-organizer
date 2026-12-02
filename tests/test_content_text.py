"""B2a 文本族功能测试 —— 编码转换 / 空白行 / 重复行 / 行增删改。

真实临时文件 + 注册表驱动（与 B1 测试同构）。
"""

import os

from features.registry import get_feature
from core.task_engine import run_task


def _mk(dir_, name, data, encoding="utf-8"):
    p = os.path.join(dir_, name)
    if isinstance(data, str):
        with open(p, "w", encoding=encoding, newline="") as f:
            f.write(data)
    else:
        with open(p, "wb") as f:
            f.write(data)
    return p


def _read(p, encoding="utf-8"):
    with open(p, "r", encoding=encoding, newline="") as f:
        return f.read()


def _run(fid, paths, params=None):
    feat = get_feature(fid)
    assert feat is not None, fid
    ctx, summary = run_task(feat, paths, dict(params or {}))
    return ctx, summary


# ════════ 修改文本文件编码 ════════

def test_change_encoding_gbk_to_utf8(tmp_path):
    p = _mk(str(tmp_path), "a.txt", "中文内容" * 60, encoding="gbk")
    ctx, s = _run("change_text_encoding", [p], {"encoding": "auto", "to_encoding": "utf-8"})
    assert s["ok"] == 1, s
    assert open(p, "rb").read() == ("中文内容" * 60).encode("utf-8")
    # 撤销：恢复 GBK 原件
    assert ctx.undo_op is not None
    ctx.undo_op.undo()
    assert open(p, "rb").read() == ("中文内容" * 60).encode("gbk")


def test_change_encoding_explicit_from(tmp_path):
    p = _mk(str(tmp_path), "b.txt", "hello", encoding="gbk")
    ctx, s = _run("change_text_encoding", [p], {"encoding": "gbk", "to_encoding": "utf-8"})
    assert s["ok"] == 1, s


def test_change_encoding_folder_expand(tmp_path):
    sub = tmp_path / "sub"
    sub.mkdir()
    _mk(str(sub), "c.txt", "x", encoding="big5")
    ctx, s = _run("change_text_encoding", [str(sub)], {"encoding": "big5", "to_encoding": "utf-8"})
    assert s["ok"] == 1, s
    assert _read(str(sub / "c.txt")) == "x"


# ════════ 删除空白行 ════════

def test_remove_blank_lines(tmp_path):
    p = _mk(str(tmp_path), "d.txt", "l1\n\n\nl2\n   \nl3\n")
    ctx, s = _run("remove_text_blank_lines", [p])
    assert s["ok"] == 1, s
    assert _read(p) == "l1\nl2\nl3\n"
    assert ctx.undo_op is not None


def test_remove_blank_lines_noop(tmp_path):
    p = _mk(str(tmp_path), "e.txt", "a\nb\n")
    ctx, s = _run("remove_text_blank_lines", [p])
    assert s["skip"] == 1, s
    assert _read(p) == "a\nb\n"


# ════════ 删除重复行 ════════

def test_remove_repeat_lines(tmp_path):
    p = _mk(str(tmp_path), "f.txt", "a\nb\na\nc\nb\n")
    ctx, s = _run("remove_text_repeat_lines", [p])
    assert s["ok"] == 1, s
    assert _read(p) == "a\nb\nc\n"


def test_remove_repeat_lines_case_sensitive(tmp_path):
    p = _mk(str(tmp_path), "g.txt", "x\nX\n")
    ctx, s = _run("remove_text_repeat_lines", [p])
    assert s["skip"] == 1, s  # 大小写不同不算重复


def test_remove_repeat_lines_dupes(tmp_path):
    p = _mk(str(tmp_path), "g2.txt", "x\nX\nx\n")
    ctx, s = _run("remove_text_repeat_lines", [p])
    assert s["ok"] == 1, s
    assert _read(p) == "x\nX\n"


# ════════ 删除或替换行 ════════

def test_delete_lines(tmp_path):
    p = _mk(str(tmp_path), "h.txt", "1\n2\n3\n4\n")
    ctx, s = _run("replace_text_line", [p], {"lines_spec": "2,4", "mode": "delete"})
    assert s["ok"] == 1, s
    assert _read(p) == "1\n3\n"


def test_replace_lines(tmp_path):
    p = _mk(str(tmp_path), "i.txt", "a\nb\nc\n")
    ctx, s = _run("replace_text_line", [p],
                  {"lines_spec": "2", "mode": "replace", "replace_text": "B"})
    assert s["ok"] == 1, s
    assert _read(p) == "a\nB\nc\n"


def test_replace_lines_empty_replace_is_delete(tmp_path):
    p = _mk(str(tmp_path), "j.txt", "a\nb\nc\n")
    ctx, s = _run("replace_text_line", [p],
                  {"lines_spec": "2", "mode": "replace", "replace_text": ""})
    assert s["ok"] == 1, s
    assert _read(p) == "a\nc\n"


def test_lines_out_of_range(tmp_path):
    p = _mk(str(tmp_path), "k.txt", "a\nb\n")
    ctx, s = _run("replace_text_line", [p], {"lines_spec": "9", "mode": "delete"})
    assert s["fail"] == 1, s
    assert _read(p) == "a\nb\n"


def test_lines_all(tmp_path):
    p = _mk(str(tmp_path), "l.txt", "a\nb\n")
    ctx, s = _run("replace_text_line", [p], {"lines_spec": "all", "mode": "delete"})
    assert s["ok"] == 1, s


# ════════ 插入行 ════════

def test_insert_line_mid(tmp_path):
    p = _mk(str(tmp_path), "m.txt", "a\nb\nc\n")
    ctx, s = _run("insert_text_line", [p], {"position": 2, "line": "X"})
    assert s["ok"] == 1, s
    assert _read(p) == "a\nX\nb\nc\n"


def test_insert_line_end(tmp_path):
    p = _mk(str(tmp_path), "n.txt", "a\nb\n")
    ctx, s = _run("insert_text_line", [p], {"position": 0, "line": "tail"})
    assert s["ok"] == 1, s
    assert _read(p) == "a\nb\ntail\n"


# ════════ handler（供跨族分发） ════════

def test_text_replace_handler(tmp_path):
    from core.rules import ReplaceRule, MODE_FUZZY
    from features.content_text import text_replace
    p = _mk(str(tmp_path), "o.txt", "Foo BAR foo\n")
    feat = get_feature("change_text_encoding")
    ctx, _ = run_task(feat, [p], {"encoding": "auto", "to_encoding": "utf-8"})
    ok, detail = text_replace(ctx, p, ReplaceRule("foo", "BAZ", MODE_FUZZY), {})
    assert ok, detail
    assert _read(p) == "BAZ BAR BAZ\n"
    assert ctx.undo_op is not None  # 分发共用账本


def test_text_template_handler(tmp_path):
    from features.content_text import text_template
    tpl = _mk(str(tmp_path), "tpl.txt", "Hello {{name}}, today is {{day}}")
    out, err = text_template(str(tpl), (["name", "day"], ["LO", "Fri"]),
                             str(tmp_path), "out.txt")
    assert err is None, err
    assert _read(out) == "Hello LO, today is Fri"
