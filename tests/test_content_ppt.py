"""B2d PPT 族测试 —— 5 功能 + 页级 handler，经 run_task 走 B1 框架。"""
import io
from PIL import Image as PILImage
from pptx import Presentation
from pptx.util import Inches

from features.registry import get_feature
from features.content_ppt import ppt_page_replace, ppt_page_insert
from features.content_common import RunUndo
from core.task_engine import TaskContext, run_task


def _run(fid, path, params=None):
    ctx, s = run_task(get_feature(fid), [path], dict(params or {}))
    return ctx, s


def _ctx(tmp_path, fname):
    return TaskContext(paths=[str(tmp_path / fname)], params={})


def _mk_ppt(path, slides=3):
    prs = Presentation()
    for i in range(slides):
        sl = prs.slides.add_slide(prs.slide_layouts[5])  # 空版式
        if i == 0:
            tf = sl.shapes.add_textbox(Inches(1), Inches(1), Inches(3), Inches(1))
            tf.text_frame.text = "内容页"
        if i == 1:
            tf = sl.shapes.add_textbox(Inches(1), Inches(1), Inches(3), Inches(1))
            tf.text_frame.text = ""  # 空文本框 = 空白页
    prs.save(path)


def _png_bytes():
    buf = io.BytesIO()
    PILImage.new("RGB", (8, 8), color=(0, 255, 0)).save(buf, format="PNG")
    return buf.getvalue()


# ── 1 删除页眉页脚（母版 ftr/dt/sldNum 占位符） ──

def test_remove_ppt_header_footer(tmp_path):
    p = str(tmp_path / "d.pptx")
    _mk_ppt(p)
    ctx, s = _run("remove_ppt_header_footer", p)
    assert s["ok"] == 1, s
    prs = Presentation(p)
    from pptx.oxml.ns import qn
    for m in prs.slide_masters:
        for sp in m._element.find(qn("p:cSld")).findall(qn("p:spTree") + "/" + qn("p:sp")):
            ph = sp.find(qn("p:nvSpPr") + "//" + qn("p:ph"))
            assert ph is None or ph.get("type") not in ("ftr", "hdr", "dt", "sldNum")


# ── 2 删除空白页 ──

def test_remove_ppt_empty(tmp_path):
    p = str(tmp_path / "d.pptx")
    _mk_ppt(p)  # slide0 有内容，slide1 空文本框
    ctx, s = _run("remove_ppt_empty", p)
    assert s["ok"] == 1, s
    prs = Presentation(p)
    assert len(prs.slides) == 1


# ── 3 删除备注 ──

def test_remove_ppt_remark(tmp_path):
    p = str(tmp_path / "d.pptx")
    _mk_ppt(p)
    prs = Presentation(p)
    prs.slides[0].notes_slide.notes_text_frame.text = "备注一"
    prs.save(p)
    ctx, s = _run("remove_ppt_remark", p)
    assert s["ok"] == 1, s
    prs = Presentation(p)
    assert not prs.slides[0].has_notes_slide


# ── 4 背景 ──

def test_change_ppt_background_color(tmp_path):
    p = str(tmp_path / "d.pptx")
    _mk_ppt(p)
    ctx, s = _run("change_ppt_background", p, {"mode": "color", "color": "3366CC"})
    assert s["ok"] == 1, s
    prs = Presentation(p)
    assert str(prs.slides[0].background.fill.fore_color.rgb) == "3366CC"


# ── 5 删除图片 ──

def test_remove_ppt_images(tmp_path):
    p = str(tmp_path / "d.pptx")
    _mk_ppt(p)
    prs = Presentation(p)
    prs.slides[0].shapes.add_picture(io.BytesIO(_png_bytes()), Inches(2), Inches(2))
    prs.save(p)
    ctx, s = _run("remove_ppt_images", p)
    assert s["ok"] == 1, s
    from pptx.enum.shapes import MSO_SHAPE_TYPE
    prs = Presentation(p)
    assert all(sh.shape_type != MSO_SHAPE_TYPE.PICTURE for sh in prs.slides[0].shapes)


# ── handler：指定页 ──

def test_ppt_page_replace_delete(tmp_path):
    p = str(tmp_path / "d.pptx")
    _mk_ppt(p, slides=3)
    ctx = _ctx(tmp_path, "d.pptx")
    ok, detail = ppt_page_replace(ctx, p, "2", "delete", "")
    assert ok, detail
    prs = Presentation(p)
    assert len(prs.slides) == 2


def test_ppt_page_insert(tmp_path):
    p = str(tmp_path / "d.pptx")
    _mk_ppt(p, slides=2)
    src = str(tmp_path / "src.txt")
    open(src, "w", encoding="utf-8").write("新页标题" + chr(10) + "正文")
    ctx = _ctx(tmp_path, "d.pptx")
    ok, detail = ppt_page_insert(ctx, p, 1, src)
    assert ok, detail
    prs = Presentation(p)
    assert len(prs.slides) == 3
    mid = prs.slides[1]
    assert any(sh.has_text_frame and "新页标题" in sh.text_frame.text for sh in mid.shapes)
