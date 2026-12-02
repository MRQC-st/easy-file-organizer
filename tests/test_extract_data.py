"""B3「数据提取」族测试 —— 5 功能，经 run_task 走 B1 框架。"""
import io
import os
import zipfile

import pytest
from PIL import Image as PILImage


def _run(fid, *paths, **params):
    from features.registry import get_feature
    from core.task_engine import run_task
    ctx, s = run_task(get_feature(fid), list(paths), dict(params or {}))
    return ctx, s


def _png_bytes(size=(8, 8), color=(255, 0, 0)):
    buf = io.BytesIO()
    PILImage.new("RGB", size, color=color).save(buf, format="PNG")
    return buf.getvalue()


# ── 1 提取文档中的图片 ──────────────────────────────────────────

def _mk_docx_with_image(p):
    from docx import Document
    d = Document()
    d.add_paragraph("文字段落")
    img = os.path.join(os.path.dirname(p), "_img.png")
    with open(img, "wb") as f:
        f.write(_png_bytes())
    d.add_picture(img)
    d.save(p)
    os.remove(img)


def test_extract_images_docx(tmp_path):
    p = str(tmp_path / "d.docx")
    _mk_docx_with_image(p)
    out = str(tmp_path / "out")
    os.makedirs(out)
    ctx, s = _run("extract_document_images", p, out_dir=out)
    assert s["ok"] == 1, s
    files = os.listdir(out)
    assert len(files) == 1 and files[0].startswith("d_") and files[0].endswith(".png")


def test_extract_images_xlsx(tmp_path):
    from openpyxl import Workbook
    from openpyxl.drawing.image import Image as XLImage
    img = os.path.join(str(tmp_path), "_img.png")
    with open(img, "wb") as f:
        f.write(_png_bytes())
    p = str(tmp_path / "t.xlsx")
    wb = Workbook()
    wb.active.add_image(XLImage(img), "A1")
    wb.save(p)
    os.remove(img)
    out = str(tmp_path / "out")
    os.makedirs(out)
    ctx, s = _run("extract_document_images", p, out_dir=out)
    assert s["ok"] == 1, s
    assert len(os.listdir(out)) == 1


def test_extract_images_pptx(tmp_path):
    from pptx import Presentation
    from pptx.util import Inches
    img = os.path.join(str(tmp_path), "_img.png")
    with open(img, "wb") as f:
        f.write(_png_bytes())
    p = str(tmp_path / "s.pptx")
    prs = Presentation()
    sl = prs.slides.add_slide(prs.slide_layouts[5])
    sl.shapes.add_picture(img, Inches(1), Inches(1))
    prs.save(p)
    os.remove(img)
    out = str(tmp_path / "out")
    os.makedirs(out)
    ctx, s = _run("extract_document_images", p, out_dir=out)
    assert s["ok"] == 1, s
    assert len(os.listdir(out)) == 1


def test_extract_images_pdf(tmp_path):
    import features.content_pdf as cp
    if not cp.fitz:
        pytest.skip("no pymupdf")
    fitz = cp.fitz
    p = str(tmp_path / "d.pdf")
    doc = fitz.open()
    pg = doc.new_page()
    pg.insert_image(fitz.Rect(50, 50, 150, 150), stream=_png_bytes())
    doc.save(p)
    doc.close()
    out = str(tmp_path / "out")
    os.makedirs(out)
    ctx, s = _run("extract_document_images", p, out_dir=out)
    assert s["ok"] == 1, s
    assert len(os.listdir(out)) == 1


def test_extract_images_none(tmp_path):
    from docx import Document
    p = str(tmp_path / "plain.docx")
    Document().save(p)
    out = str(tmp_path / "out")
    os.makedirs(out)
    ctx, s = _run("extract_document_images", p, out_dir=out)
    assert s["fail"] == 1, s  # 未找到图片


# ── 2 提取 Word、PPT、PDF 的页 ─────────────────────────────────

def _mk_docx_sections(p, n=3):
    """每段一节（与 B2 test_content_dispatch._mk_docx sections=True 同构）。"""
    from docx import Document
    from docx.enum.section import WD_SECTION_START
    d = Document()
    for i in range(n):
        d.add_paragraph("S%d" % (i + 1))
        if i < n - 1:
            d.add_section(WD_SECTION_START.NEW_PAGE)
    d.save(p)


def test_extract_pages_docx(tmp_path):
    p = str(tmp_path / "d.docx")
    _mk_docx_sections(p, 3)
    out = str(tmp_path / "out")
    os.makedirs(out)
    ctx, s = _run("extract_document_pages", p, pages="2", out_dir=out)
    assert s["ok"] == 1, s
    outs = os.listdir(out)
    assert len(outs) == 1 and outs[0].endswith(".docx")
    from docx import Document
    texts = [q.text for q in Document(os.path.join(out, outs[0])).paragraphs]
    assert "S2" in texts and "S1" not in texts and "S3" not in texts
    # 源文件不动
    texts = [q.text for q in Document(p).paragraphs]
    assert all("S%d" % i in texts for i in (1, 2, 3))


def test_extract_pages_pptx(tmp_path):
    from pptx import Presentation
    p = str(tmp_path / "s.pptx")
    prs = Presentation()
    for i in range(4):
        prs.slides.add_slide(prs.slide_layouts[5])
    prs.save(p)
    out = str(tmp_path / "out")
    os.makedirs(out)
    ctx, s = _run("extract_document_pages", p, pages="2,4", out_dir=out)
    assert s["ok"] == 1, s
    outs = os.listdir(out)
    prs2 = Presentation(os.path.join(out, outs[0]))
    assert len(prs2.slides) == 2
    assert len(Presentation(p).slides) == 4  # 源文件不动


def test_extract_pages_pdf(tmp_path):
    import features.content_pdf as cp
    if not cp.fitz:
        pytest.skip("no pymupdf")
    fitz = cp.fitz
    p = str(tmp_path / "d.pdf")
    doc = fitz.open()
    for i in range(5):
        pg = doc.new_page()
        pg.insert_text(fitz.Point(72, 100), "P%d" % (i + 1))
    doc.save(p)
    doc.close()
    out = str(tmp_path / "out")
    os.makedirs(out)
    ctx, s = _run("extract_document_pages", p, pages="2-4", out_dir=out)
    assert s["ok"] == 1, s
    outs = os.listdir(out)
    doc = fitz.open(os.path.join(out, outs[0]))
    t = "".join(pg.get_text() for pg in doc)
    doc.close()
    assert "P2" in t and "P4" in t and "P1" not in t and "P5" not in t


def test_extract_pages_bad_spec(tmp_path):
    from docx import Document
    p = str(tmp_path / "d.docx")
    Document().save(p)
    out = str(tmp_path / "out")
    os.makedirs(out)
    ctx, s = _run("extract_document_pages", p, pages="9", out_dir=out)
    assert s["fail"] == 1, s


# ── 3 提取 PPT 中的备注 ────────────────────────────────────────

def test_extract_ppt_remarks(tmp_path):
    from pptx import Presentation
    p = str(tmp_path / "s.pptx")
    prs = Presentation()
    sl = prs.slides.add_slide(prs.slide_layouts[5])
    sl.notes_slide.notes_text_frame.text = "第一条备注"
    prs.slides.add_slide(prs.slide_layouts[5])
    prs.save(p)
    ctx, s = _run("extract_ppt_remarks", p)  # 默认输出到同目录
    assert s["ok"] == 1, s
    out = str(tmp_path / "PPT备注汇总.txt")
    assert os.path.isfile(out)
    with open(out, "r", encoding="utf-8") as f:
        content = f.read()
    assert "第一条备注" in content and "s.pptx" in content


def test_extract_ppt_remarks_csv(tmp_path):
    from pptx import Presentation
    p = str(tmp_path / "s.pptx")
    prs = Presentation()
    prs.slides.add_slide(prs.slide_layouts[5]).notes_slide.notes_text_frame.text = "备注A"
    prs.save(p)
    out_file = str(tmp_path / "notes.csv")
    ctx, s = _run("extract_ppt_remarks", p, out_file=out_file)
    assert s["ok"] == 1, s
    with open(out_file, "r", encoding="utf-8-sig") as f:
        assert "备注A" in f.read()


def test_extract_ppt_remarks_no_notes(tmp_path):
    from pptx import Presentation
    p = str(tmp_path / "s.pptx")
    prs = Presentation()
    prs.slides.add_slide(prs.slide_layouts[5])
    prs.save(p)
    ctx, s = _run("extract_ppt_remarks", p)
    assert s["ok"] == 1, s  # 汇总成功，0 条备注


# ── 4 提取文件路径名称清单 ─────────────────────────────────────

def test_extract_file_list(tmp_path):
    f1 = tmp_path / "a.txt"
    f1.write_text("hello", encoding="utf-8")
    f2 = tmp_path / "b.py"
    f2.write_text("print(1)", encoding="utf-8")
    out_file = str(tmp_path / "清单.xlsx")
    ctx, s = _run("extract_file_list", str(f1), str(f2), out_file=out_file)
    assert s["ok"] == 2, s
    assert os.path.isfile(out_file)
    from openpyxl import load_workbook
    wb = load_workbook(out_file)
    rows = list(wb.active.iter_rows(values_only=True))
    assert rows[0][:3] == ("路径", "文件名", "扩展名")
    names = {r[1] for r in rows[1:]}
    assert names == {"a.txt", "b.py"}
    exts = {r[1]: r[2] for r in rows[1:]}
    assert exts == {"a.txt": ".txt", "b.py": ".py"}
    sizes = {r[1]: r[3] for r in rows[1:]}
    assert sizes["a.txt"] == "0.0"  # 5 字节 < 1KB


def test_extract_file_list_default_name(tmp_path):
    f1 = tmp_path / "a.txt"
    f1.write_text("hi", encoding="utf-8")
    ctx, s = _run("extract_file_list", str(f1))
    assert s["ok"] == 1, s
    assert os.path.isfile(str(tmp_path / "文件清单.xlsx"))


# ── 5 提取文件夹路径名称清单 ───────────────────────────────────

def _mk_tree(root):
    sub = os.path.join(str(root), "sub")
    os.makedirs(sub)
    (root / "f1.txt").write_text("1", encoding="utf-8")
    (root / "f2.log").write_text("2", encoding="utf-8")
    with open(os.path.join(sub, "f3.txt"), "w", encoding="utf-8") as f:
        f.write("3")
    return sub


def test_extract_folder_list_recursive(tmp_path):
    _mk_tree(tmp_path)
    out_file = str(tmp_path / "树清单.xlsx")
    ctx, s = _run("extract_folder_list", str(tmp_path), recursive=True,
                  out_file=out_file)
    assert s["ok"] == 1, s
    from openpyxl import load_workbook
    rows = list(load_workbook(out_file).active.iter_rows(values_only=True))
    assert rows[0][:2] == ("类型", "路径")
    types = [r[0] for r in rows[1:]]
    assert types.count("文件") == 3 and types.count("文件夹") == 1  # sub（根目录本身不列出）
    paths = [r[1] for r in rows[1:]]
    assert any(p.endswith("f3.txt") for p in paths)


def test_extract_folder_list_flat(tmp_path):
    _mk_tree(tmp_path)
    out_file = str(tmp_path / "平清单.csv")
    ctx, s = _run("extract_folder_list", str(tmp_path), recursive=False,
                  out_file=out_file)
    assert s["ok"] == 1, s
    with open(out_file, "r", encoding="utf-8-sig") as f:
        content = f.read()
    assert "f1.txt" in content and "sub" in content
    assert "f3.txt" not in content  # 非递归不含子文件夹内文件
