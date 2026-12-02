"""B2b Word 族测试 —— 9 个功能（注册表驱动，与 B1/B2a 同构）。"""
import io

from docx import Document
from docx.enum.section import WD_SECTION_START
from docx.oxml.ns import qn
try:  # python-docx >= 1.0
    from docx.oxml.parser import parse_xml
except ImportError:  # 0.8.11
    from docx.oxml import parse_xml
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.shared import Pt

from features.registry import get_feature
from core.task_engine import run_task

NS_W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


def _run(fid, path, params=None):
    ctx, s = run_task(get_feature(fid), [path], dict(params or {}))
    return ctx, s


def _save(path, doc):
    buf = io.BytesIO()
    doc.save(buf)
    with open(path, "wb") as f:
        f.write(buf.getvalue())


def _mk_doc(path, paras=("hello", "world"), sections=1):
    doc = Document()
    for p in paras:
        doc.add_paragraph(p)
    for _ in range(sections - 1):
        doc.add_section(WD_SECTION_START.NEW_PAGE)
    _save(path, doc)
    return doc



def _raw(tag, attrs=(), children_xml="", ns=NS_W):
    """tag/attrs 用前缀名（'w:id'），children_xml 为完整片段字符串。"""
    decl = 'xmlns:w="%s" xmlns:r="%s" xmlns:v="%s"' % (
        NS_W, NS_R, "urn:schemas-microsoft-com:vml")
    a = " ".join('%s="%s"' % (k, v) for k, v in attrs)
    return parse_xml('<w:%s %s %s>%s</w:%s>' % (tag, decl, a, children_xml, tag))


# ── 1 添加页眉页脚 ──

def test_add_word_header_footer(tmp_path):
    p = str(tmp_path / "d.docx")
    _mk_doc(p)
    ctx, s = _run("add_word_header_footer", p,
                  {"header_left": "L", "header_center": "C", "header_right": "R",
                   "footer_left": "&P", "footer_center": "", "footer_right": "/&N"})
    assert s["ok"] == 1, s
    doc = Document(p)
    assert doc.sections[0].header.paragraphs[0].text == "L\tC\tR"
    assert "&P" in doc.sections[0].footer.paragraphs[0].text


# ── 2 删除页眉页脚 ──

def test_remove_word_header_footer(tmp_path):
    p = str(tmp_path / "d.docx")
    _mk_doc(p)
    doc = Document(p)
    h = doc.sections[0].header
    h.is_linked_to_previous = False
    h.paragraphs[0].add_run("header text")
    _save(p, doc)
    ctx, s = _run("remove_word_header_footer", p)
    assert s["ok"] == 1, s
    doc2 = Document(p)
    assert all(t.text == "" for t in doc2.sections[0].header.paragraphs)


# ── 3 删除图片 ──

def test_remove_word_images(tmp_path):
    from PIL import Image
    p = str(tmp_path / "d.docx")
    _mk_doc(p)
    doc = Document(p)
    run = doc.paragraphs[0].add_run()
    img = io.BytesIO()
    Image.new("RGB", (64, 64), (255, 0, 0)).save(img, format="PNG")
    img.seek(0)
    run.add_picture(img, width=Pt(72))
    _save(p, doc)
    ctx, s = _run("remove_word_images", p, {"include_hf": True})
    assert s["ok"] == 1, s
    doc2 = Document(p)
    assert list(doc2.element.body.iter(qn("w:drawing"))) == []


# ── 4 删除批注 ──

def test_remove_word_comments(tmp_path):
    p = str(tmp_path / "d.docx")
    _mk_doc(p)
    doc = Document(p)
    p0 = doc.paragraphs[0]._p
    p0.append(_raw("commentRangeStart", [("w:id", "0")]))
    p0.append(_raw("commentRangeEnd", [("w:id", "0")]))
    r = _raw("r", [], '<w:commentReference %s w:id="0"/>' % 'xmlns:w="%s"' % NS_W)
    p0.append(r)
    _save(p, doc)
    ctx, s = _run("remove_word_comments", p)
    assert s["ok"] == 1, s
    doc2 = Document(p)
    b2 = doc2.element.body
    assert list(b2.iter(qn("w:commentRangeStart"))) == []
    assert list(b2.iter(qn("w:commentReference"))) == []


# ── 5 取消链接 ──

def test_remove_word_links(tmp_path):
    p = str(tmp_path / "d.docx")
    _mk_doc(p)
    doc = Document(p)
    rid = doc.part.relate_to("https://example.com/", RT.HYPERLINK, is_external=True)
    hl = _raw("hyperlink", [("w:anchor", "x"), ("r:id", rid)],
              '<w:r><w:t>linked text</w:t></w:r>')
    doc.paragraphs[0]._p.append(hl)
    _save(p, doc)
    ctx, s = _run("remove_word_links", p)
    assert s["ok"] == 1, s
    doc2 = Document(p)
    assert list(doc2.element.body.iter(qn("w:hyperlink"))) == []
    assert "linked text" in doc2.paragraphs[0].text


# ── 6 更新或删除域 ──

def _add_field(doc, text="PAGE"):
    p = doc.add_paragraph()
    p._p.append(_raw("fldSimple", [("w:instr", " PAGE ")],
                      '<w:r><w:t>1</w:t></w:r>'))
    return p


def test_update_word_fields(tmp_path):
    p = str(tmp_path / "d.docx")
    _mk_doc(p)
    doc = Document(p)
    _add_field(doc)
    _save(p, doc)
    ctx, s = _run("update_or_remove_word_fields", p, {"mode": "update"})
    assert s["ok"] == 1, s
    doc2 = Document(p)
    s_el = doc2.settings.element
    assert s_el.find(qn("w:updateFields")) is not None
    assert s_el.find(qn("w:updateFields")).get(qn("w:val")) == "true"


def test_remove_word_fields(tmp_path):
    p = str(tmp_path / "d.docx")
    _mk_doc(p)
    doc = Document(p)
    _add_field(doc)
    _save(p, doc)
    ctx, s = _run("update_or_remove_word_fields", p, {"mode": "delete"})
    assert s["ok"] == 1, s
    doc2 = Document(p)
    assert list(doc2.element.body.iter(qn("w:fldSimple"))) == []


# ── 7 设置格式 ──

def test_set_word_format(tmp_path):
    p = str(tmp_path / "d.docx")
    _mk_doc(p, paras=("a", "b"))
    ctx, s = _run("set_word_format", p,
                  {"space_before": "12", "space_after": "6",
                   "line_spacing": "1.5", "alignment": "center"})
    assert s["ok"] == 1, s
    doc2 = Document(p)
    f = doc2.paragraphs[0].paragraph_format
    assert f.space_before == Pt(12)
    assert f.space_after == Pt(6)
    assert f.line_spacing == 1.5
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    assert f.alignment == WD_ALIGN_PARAGRAPH.CENTER


# ── 8 修订 ──

def _add_revisions(doc):
    p = doc.paragraphs[0]._p
    ins = _raw("ins", [("w:id", "1"), ("w:author", "t"), ("w:date", "2024-01-01T00:00:00Z")],
               '<w:r><w:t>NEW</w:t></w:r>')
    p.append(ins)
    dele = _raw("del", [("w:id", "2"), ("w:author", "t"), ("w:date", "2024-01-01T00:00:00Z")],
                '<w:r><w:delText>OLD</w:delText></w:r>')
    p.append(dele)


def test_word_revisions_accept(tmp_path):
    p = str(tmp_path / "d.docx")
    _mk_doc(p, paras=("base",))
    doc = Document(p)
    _add_revisions(doc)
    _save(p, doc)
    ctx, s = _run("word_revisions", p, {"action": "accept"})
    assert s["ok"] == 1, s
    doc2 = Document(p)
    assert "NEW" in doc2.paragraphs[0].text
    assert "OLD" not in doc2.paragraphs[0].text
    assert list(doc2.element.body.iter(qn("w:ins"))) == []


def test_word_revisions_reject(tmp_path):
    p = str(tmp_path / "d.docx")
    _mk_doc(p, paras=("base",))
    doc = Document(p)
    _add_revisions(doc)
    _save(p, doc)
    ctx, s = _run("word_revisions", p, {"action": "reject"})
    assert s["ok"] == 1, s
    doc2 = Document(p)
    assert "NEW" not in doc2.paragraphs[0].text
    assert "OLD" in doc2.paragraphs[0].text


# ── 9 删除空白 ──

def test_remove_word_empty(tmp_path):
    p = str(tmp_path / "d.docx")
    _mk_doc(p, paras=("keep", "", "", "x"))
    doc = Document(p)
    # 手动插入两个空段落
    doc.add_paragraph("")
    doc.add_paragraph("")
    _save(p, doc)
    before = len(Document(p).paragraphs)
    ctx, s = _run("remove_word_empty", p)
    assert s["ok"] == 1, s
    doc2 = Document(p)
    texts = [q.text for q in doc2.paragraphs]
    assert "keep" in texts and "x" in texts
    assert "" not in texts
    assert len(doc2.paragraphs) == before - 4
