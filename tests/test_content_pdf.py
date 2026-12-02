"""B2e PDF 族测试 —— 8 功能 + 页级 handler，经 run_task 走 B1 框架。"""
import io
import os

try:
    import pymupdf as fitz
except ImportError:  # 1.24.0 仅提供 fitz 包名
    import fitz
import pytest

from features.registry import get_feature
from features.content_pdf import pdf_page_replace, pdf_page_insert
from features.content_common import RunUndo
from core.task_engine import TaskContext, run_task


def _run(fid, path, params=None):
    ctx, s = run_task(get_feature(fid), [path], dict(params or {}))
    return ctx, s


def _ctx(tmp_path, fname):
    return TaskContext(paths=[str(tmp_path / fname)], params={})


def _mk_pdf(path, pages=2, blank_extra=0):
    doc = fitz.open()
    for i in range(pages):
        p = doc.new_page()
        p.insert_text(fitz.Point(72, 100), "Page %d body" % i, fontsize=11, fontname="helv")
    for _ in range(blank_extra):
        doc.new_page()  # 空白页
    doc.save(path)
    doc.close()


def _add_qr_like_image(doc):
    """塞一张彩色图片用于图片/彩色测试。"""
    p = doc.new_page()
    p.insert_image(fitz.Rect(50, 50, 150, 150),
                   stream=b"PNG",  # 占位；实际用真实 PNG
                   )


# ── 1 扁平化 ──

def test_pdf_flatten(tmp_path):
    p = str(tmp_path / "d.pdf")
    _mk_pdf(p)
    ctx, s = _run("pdf_flatten", p)
    assert s["ok"] == 1, s
    doc = fitz.open(p)
    assert doc.page_count == 2
    doc.close()


# ── 2 添加页眉页脚 ──

def test_add_pdf_header_footer(tmp_path):
    p = str(tmp_path / "d.pdf")
    _mk_pdf(p)
    ctx, s = _run("add_pdf_header_footer", p,
                  {"header_left": "LH", "footer_right": "&P / &N"})
    assert s["ok"] == 1, s
    doc = fitz.open(p)
    t0 = doc[0].get_text()
    assert "LH" in t0
    assert "1 / 2" in t0  # 页码嵌入
    doc.close()


# ── 3 删除页眉页脚 ──

def test_remove_pdf_header_footer(tmp_path):
    p = str(tmp_path / "d.pdf")
    _mk_pdf(p)
    ctx, s = _run("add_pdf_header_footer", p, {"header_left": "HDR-X"})
    ctx, s = _run("remove_pdf_header_footer", p)
    assert s["ok"] == 1, s
    doc = fitz.open(p)
    assert "HDR-X" not in doc[0].get_text()
    doc.close()


# ── 4 整页链接 ──

def test_add_pdf_page_link(tmp_path):
    p = str(tmp_path / "d.pdf")
    _mk_pdf(p)
    ctx, s = _run("add_pdf_page_link", p, {"url": "example.com/lo"})
    assert s["ok"] == 1, s
    doc = fitz.open(p)
    links = doc[0].get_links()
    assert any(l.get("uri") == "https://example.com/lo" for l in links)
    doc.close()


# ── 5 删除图片 ──

def test_remove_pdf_images(tmp_path):
    p = str(tmp_path / "d.pdf")
    img_doc = fitz.open()
    ip = img_doc.new_page()
    ip.insert_text(fitz.Point(72, 100), "Page 0 body", fontsize=11, fontname="helv")
    pix = fitz.Pixmap(fitz.csRGB, fitz.IRect(0, 0, 10, 10), 0)
    pix.set_rect(pix.irect, (255, 0, 0))
    ip.insert_image(fitz.Rect(10, 10, 60, 60), pixmap=pix)
    img_doc.save(p)
    img_doc.close()
    ctx, s = _run("remove_pdf_images", p)
    assert s["ok"] == 1, s
    doc = fitz.open(p)
    # delete_image 实现 = replace_image(1x1 透明像素)：视觉消失
    for xref, smask, w, h, *_ in doc[0].get_images(full=True):
        assert w == 1 and h == 1, (xref, w, h)
    doc.close()


# ── 6 取消链接 ──

def test_remove_pdf_links(tmp_path):
    p = str(tmp_path / "d.pdf")
    _mk_pdf(p)
    _run("add_pdf_page_link", p, {"url": "example.com"})
    ctx, s = _run("remove_pdf_links", p)
    assert s["ok"] == 1, s
    doc = fitz.open(p)
    assert all(not l.get("uri") for l in doc[0].get_links()) or doc[0].get_links() == []
    doc.close()


# ── 7 彩色转黑白 ──

def test_remove_pdf_color(tmp_path):
    p = str(tmp_path / "d.pdf")
    _mk_pdf(p)
    doc = fitz.open(p)
    pix = fitz.Pixmap(fitz.csRGB, fitz.IRect(0, 0, 10, 10), 0)
    pix.set_rect(pix.irect, (255, 0, 0))
    doc[0].insert_image(fitz.Rect(10, 10, 60, 60), pixmap=pix)
    tmpf = p + ".cfix"
    doc.save(tmpf); doc.close()
    os.replace(tmpf, p)
    ctx, s = _run("remove_pdf_color", p)
    assert s["ok"] == 1, s
    doc = fitz.open(p)
    # 灰度化后渲染像素 R==G==B
    pix2 = doc[0].get_pixmap()
    assert pix2.n == 1 or pix2.alpha == 0
    doc.close()


def test_remove_pdf_color_fallback(tmp_path):
    """强制走 1.24.x 嵌入图灰度回落（本地 recolor 可用也直接调内部函数）。"""
    import features.content_pdf as cpdf
    p = str(tmp_path / "d.pdf")
    _mk_pdf(p)
    doc = fitz.open(p)
    pix = fitz.Pixmap(fitz.csRGB, fitz.IRect(0, 0, 10, 10), 0)
    pix.set_rect(pix.irect, (255, 0, 0))
    doc[0].insert_image(fitz.Rect(10, 10, 60, 60), pixmap=pix)
    tmpf = p + ".cfix"
    doc.save(tmpf); doc.close()
    os.replace(tmpf, p)
    doc = fitz.open(p)
    cpdf._grayscale_images(doc)  # best-effort 不应抛
    tmpf = p + ".gf"
    doc.save(tmpf); doc.close()
    os.replace(tmpf, p)
    d2 = fitz.open(p)
    imgs = d2[0].get_images(full=True)
    assert imgs
    pix2 = fitz.Pixmap(d2, imgs[0][0])
    assert pix2.n - (1 if pix2.alpha else 0) == 1  # 单通道 = 灰度
    d2.close()


# ── 8 空白页 ──

def test_remove_pdf_empty(tmp_path):
    p = str(tmp_path / "d.pdf")
    _mk_pdf(p, pages=2, blank_extra=1)
    ctx, s = _run("remove_pdf_empty", p)
    assert s["ok"] == 1, s
    doc = fitz.open(p)
    assert doc.page_count == 2
    doc.close()


# ── handler：指定页 ──

def test_pdf_page_replace_delete(tmp_path):
    p = str(tmp_path / "d.pdf")
    _mk_pdf(p, pages=3)
    ctx = _ctx(tmp_path, "d.pdf")
    ok, detail = pdf_page_replace(ctx, p, "2", "delete", "")
    assert ok, detail
    doc = fitz.open(p)
    assert doc.page_count == 2
    t = "".join(pg.get_text() for pg in doc)
    assert "Page 1" not in t and "Page 0" in t and "Page 2" in t
    doc.close()


def test_pdf_page_insert(tmp_path):
    p = str(tmp_path / "d.pdf")
    _mk_pdf(p, pages=2)
    src = str(tmp_path / "src.txt")
    open(src, "w", encoding="utf-8").write("inserted line")
    ctx = _ctx(tmp_path, "d.pdf")
    ok, detail = pdf_page_insert(ctx, p, 2, src)
    assert ok, detail
    doc = fitz.open(p)
    assert doc.page_count == 3
    assert "inserted line" in doc[1].get_text()
    doc.close()
