"""Word 分发 handler 测试 —— 查找替换 / 模板 / 指定页操作。"""
import io

from docx import Document
from docx.enum.section import WD_SECTION_START

from features.content_word import (
    word_replace, word_template, word_page_replace, word_page_insert,
)
from features.content_common import RunUndo
from core.task_engine import TaskContext


def _ctx(tmp_path, fname):
    return TaskContext(paths=[str(tmp_path / fname)], params={})


def _mk_doc(path, sections_layout):
    """sections_layout: [(节内段落), ...] —— 每节内容写完即加分页节。"""
    doc = Document()
    for i, paras in enumerate(sections_layout):
        for p in paras:
            doc.add_paragraph(p)
        if i < len(sections_layout) - 1:
            doc.add_section(WD_SECTION_START.NEW_PAGE)
    buf = io.BytesIO()
    doc.save(buf)
    with open(path, "wb") as f:
        f.write(buf.getvalue())


def _rule(old, new, mode="exact"):
    from core.rules import ReplaceRule
    return ReplaceRule(find=old, replace=new, mode=mode)


# ── 查找替换 ──

def test_word_replace(tmp_path):
    p = str(tmp_path / "d.docx")
    _mk_doc(p, (("Hello World", "plain"),))
    undo = RunUndo(_ctx(tmp_path, "d.docx"), "替换")
    ok, detail = word_replace(_ctx(tmp_path, "d.docx"), p, _rule("World", "LO"), {}, undo)
    assert ok, detail
    undo.finalize(changed=True)
    doc = Document(p)
    assert doc.paragraphs[0].text == "Hello LO"
    assert doc.paragraphs[1].text == "plain"


def test_word_replace_no_match(tmp_path):
    p = str(tmp_path / "d.docx")
    _mk_doc(p, (("abc",),))
    ok, detail = word_replace(_ctx(tmp_path, "d.docx"), p, _rule("zzz", "q"), {},
                              RunUndo(_ctx(tmp_path, "d.docx"), "x"))
    assert not ok and "未找到" in detail


# ── 模板 ──

def test_word_template(tmp_path):
    tpl = str(tmp_path / "t.docx")
    out = str(tmp_path / "out.docx")
    _mk_doc(tpl, (("Hello {{name}}, welcome to {{place}}",),))
    path, err = word_template(tpl, [("name", "LO"), ("place", "afanc")], out)
    assert err is None and path == out
    doc = Document(out)
    assert doc.paragraphs[0].text == "Hello LO, welcome to afanc"


# ── 指定页删除/替换（节语义） ──

def test_word_page_replace_delete(tmp_path):
    p = str(tmp_path / "d.docx")
    _mk_doc(p, (("S1-a", "S1-b"), ("S2-a", "S2-b"), ("S3-a",)))
    undo = RunUndo(_ctx(tmp_path, "d.docx"), "删页")
    ok, detail = word_page_replace(_ctx(tmp_path, "d.docx"), p, "2", "delete", "", undo)
    assert ok, detail
    undo.finalize(changed=True)
    doc = Document(p)
    texts = [q.text for q in doc.paragraphs]
    assert "S1-a" in texts and "S1-b" in texts
    assert "S2-a" not in texts and "S2-b" not in texts
    assert "S3-a" in texts
    assert len(doc.sections) == 2


def test_word_page_replace_with_text(tmp_path):
    p = str(tmp_path / "d.docx")
    src = str(tmp_path / "src.txt")
    open(src, "w", encoding="utf-8").write("new line 1\nnew line 2")
    _mk_doc(p, (("S1-a",), ("S2-a",)))
    undo = RunUndo(_ctx(tmp_path, "d.docx"), "替换页")
    ok, detail = word_page_replace(_ctx(tmp_path, "d.docx"), p, "2", "replace", src, undo)
    assert ok, detail
    undo.finalize(changed=True)
    doc = Document(p)
    texts = [q.text for q in doc.paragraphs]
    assert "S1-a" in texts and "new line 1" in texts and "new line 2" in texts
    assert "S2-a" not in texts


def test_word_page_insert(tmp_path):
    p = str(tmp_path / "d.docx")
    src = str(tmp_path / "src.txt")
    open(src, "w", encoding="utf-8").write("inserted")
    _mk_doc(p, (("S1-a",), ("S2-a",)))
    undo = RunUndo(_ctx(tmp_path, "d.docx"), "插页")
    ok, detail = word_page_insert(_ctx(tmp_path, "d.docx"), p, 2, src, undo)
    assert ok, detail
    undo.finalize(changed=True)
    doc = Document(p)
    texts = [q.text for q in doc.paragraphs]
    i_ins, i_s2, i_s1 = texts.index("inserted"), texts.index("S2-a"), texts.index("S1-a")
    assert i_s1 < i_ins < i_s2  # 插入在第 2 节内容之前
