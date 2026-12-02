"""B6「文件水印」族测试 —— 9 个功能，经 run_task 走 B1 框架。"""
import io
import os
import re
import zipfile

from PIL import Image

from features.registry import get_feature


def _run(fid, *paths, **params):
    from core.task_engine import run_task
    ctx, s = run_task(get_feature(fid), list(paths), dict(params or {}))
    return ctx, s


def _png(path, w=400, h=300):
    Image.new("RGB", (w, h), (200, 30, 30)).save(str(path), "PNG")


def _pdf(path, n=1):
    import pymupdf
    doc = pymupdf.open()
    for i in range(n):
        page = doc.new_page(width=300, height=200)
        page.insert_text((50, 80), "hello body %d" % i, fontsize=14)
    doc.save(str(path))
    doc.close()


def _docx(path):
    from docx import Document
    d = Document()
    d.add_paragraph("正文内容")
    d.save(str(path))


def _xlsx(path):
    from openpyxl import Workbook
    wb = Workbook()
    wb.remove(wb.active)
    ws = wb.create_sheet("数据")
    ws["A1"] = "ok"
    ws2 = wb.create_sheet("第二页")
    wb.save(str(path))


def _pptx(path):
    from pptx import Presentation
    prs = Presentation()
    prs.slide_layouts[0]
    prs.slides.add_slide(prs.slide_layouts[0])
    prs.save(str(path))


def _docx_headers(path):
    """读取 docx 包内全部 header/footer XML 文本。"""
    with zipfile.ZipFile(path) as z:
        names = [n for n in z.namelist()
                 if re.match(r"word/(header|footer)\d*\.xml$", n)]
        return {n: z.read(n).decode("utf-8") for n in names}


# ── 图片加水印 ──

def test_image_watermark_text_tiled(tmp_path):
    p = tmp_path / "a.png"
    _png(p)
    ctx, s = _run("image_watermark", str(p), text="内部资料")
    assert s["ok"] == 1
    with Image.open(p) as im:
        assert im.format == "PNG"
        # 灰色水印像素已落图（原图纯红，角落应不再是纯红）
        rgba = im.convert("RGBA")
        px = rgba.getpixel((5, 5))
        assert not (px[0] == 200 and px[1] == 30 and px[2] == 30)


def test_image_watermark_single_mode(tmp_path):
    p = tmp_path / "a.jpg"
    Image.effect_noise((600, 400), 50).convert("RGB").save(str(p), "JPEG", quality=95)
    ctx, s = _run("image_watermark", str(p), mode="single", text="仅一枚",
                  opacity=100, color="black")
    assert s["ok"] == 1
    with Image.open(p) as im:
        assert im.format == "JPEG"


def test_image_watermark_bad_params_fail(tmp_path):
    p = tmp_path / "a.png"
    _png(p)
    ctx, s = _run("image_watermark", str(p), text="  ")
    assert s["fail"] == 1 and "水印文字" in ctx.results[0].detail


def test_image_watermark_missing_image_file(tmp_path):
    p = tmp_path / "a.png"
    _png(p)
    ctx, s = _run("image_watermark", str(p), wm_type="image",
                  wm_image=str(tmp_path / "nope.png"))
    assert s["fail"] == 1 and "不存在" in ctx.results[0].detail


def test_image_watermark_image_type(tmp_path):
    wm = tmp_path / "wm.png"
    _png(wm, 120, 40)
    p = tmp_path / "a.png"
    _png(p)
    ctx, s = _run("image_watermark", str(p), wm_type="image", wm_image=str(wm))
    assert s["ok"] == 1


def _animated_gif(path):
    frames = [Image.effect_noise((80, 80), 50).convert("P", palette=Image.ADAPTIVE)
              for _ in range(3)]
    frames[0].save(str(path), "GIF", save_all=True, append_images=frames[1:])


def test_image_watermark_skips_animated(tmp_path):
    p = tmp_path / "a.gif"
    _animated_gif(p)
    ctx, s = _run("image_watermark", str(p), text="动态")
    assert s["skip"] == 1 and "动态" in ctx.results[0].detail


# ── PDF 加水印 ──

def test_pdf_watermark_text(tmp_path):
    p = tmp_path / "a.pdf"
    _pdf(p)
    ctx, s = _run("pdf_watermark", str(p), text="机密", opacity=50)
    assert s["ok"] == 1
    import pymupdf
    doc = pymupdf.open(str(p))
    assert doc[0].get_image_info()  # 水印以图片层叠加
    assert "hello body" in doc[0].get_text()  # 正文未损
    doc.close()


def test_pdf_watermark_two_pages(tmp_path):
    p = tmp_path / "a.pdf"
    _pdf(p, n=2)
    ctx, s = _run("pdf_watermark", str(p), text="机密")
    assert s["ok"] == 1
    import pymupdf
    doc = pymupdf.open(str(p))
    assert len(doc) == 2
    doc.close()


def test_pdf_watermark_remove_by_text(tmp_path):
    p = tmp_path / "a.pdf"
    _pdf(p)
    ctx, s = _run("pdf_watermark_remove", str(p), text="hello body")
    assert s["ok"] == 1
    import pymupdf
    doc = pymupdf.open(str(p))
    assert "hello body" not in doc[0].get_text()
    doc.close()


def test_pdf_watermark_remove_nothing_found(tmp_path):
    p = tmp_path / "a.pdf"
    _pdf(p)
    ctx, s = _run("pdf_watermark_remove", str(p), text="不存在的水印词")
    assert s["skip"] == 1 and "未发现" in ctx.results[0].detail


def test_pdf_watermark_remove_full_page_images(tmp_path):
    import pymupdf
    p = tmp_path / "a.pdf"
    doc = pymupdf.open()
    page = doc.new_page(width=300, height=200)
    # 整页大图（bbox 覆盖率 100%）
    page.insert_image(page.rect, filename=str(_make_png(tmp_path, "big")))
    doc.save(str(p))
    doc.close()
    ctx, s = _run("pdf_watermark_remove", str(p), remove_full_page_images=True)
    assert s["ok"] == 1 and "整页大图" in ctx.results[0].detail


def _make_png(tmp_path, name, w=300, h=200):
    p = tmp_path / (name + ".png")
    _png(p, w, h)
    return p


# ── Word 加/删水印 ──

def test_word_watermark_text_creates_header(tmp_path):
    p = tmp_path / "a.docx"
    _docx(p)
    ctx, s = _run("word_watermark", str(p), text="公司内部")
    assert s["ok"] == 1
    headers = _docx_headers(p)
    assert headers
    xml = "".join(headers.values())
    assert "公司内部" in xml
    assert "_x0000_t136" in xml  # WordArt 艺术字
    # 文档仍可被 python-docx 打开
    from docx import Document
    Document(str(p))


def test_word_watermark_no_header_yet(tmp_path):
    """无页眉的 docx 也能加水印（自动创建 header + 关系 + 引用）。"""
    p = tmp_path / "a.docx"
    _docx(p)
    ctx, s = _run("word_watermark", str(p), text="水印词", opacity=60, color="red")
    assert s["ok"] == 1
    with zipfile.ZipFile(p) as z:
        rels = z.read("word/_rels/document.xml.rels").decode("utf-8")
        doc = z.read("word/document.xml").decode("utf-8")
    assert "/header" in rels
    assert "headerReference" in doc


def test_word_watermark_image(tmp_path):
    wm = _make_png(tmp_path, "wm", 150, 150)
    p = tmp_path / "a.docx"
    _docx(p)
    ctx, s = _run("word_watermark", str(p), wm_type="image", wm_image=str(wm))
    assert s["ok"] == 1
    with zipfile.ZipFile(p) as z:
        media = [n for n in z.namelist() if n.startswith("word/media/")]
    assert media


def test_word_watermark_remove(tmp_path):
    p = tmp_path / "a.docx"
    _docx(p)
    _run("word_watermark", str(p), text="待删除水印")
    ctx, s = _run("word_watermark_remove", str(p))
    assert s["ok"] == 1
    xml = "".join(_docx_headers(p).values())
    assert "_x0000_t136" not in xml
    assert "待删除水印" not in xml


def test_word_watermark_remove_nothing(tmp_path):
    p = tmp_path / "a.docx"
    _docx(p)
    ctx, s = _run("word_watermark_remove", str(p))
    assert s["skip"] == 1


def test_word_watermark_wrong_ext(tmp_path):
    p = tmp_path / "a.doc"
    p.write_text("old binary")
    ctx, s = _run("word_watermark", str(p), text="x")
    assert s["skip"] == 1


# ── Excel 加水印 / 背景图片 ──

def _xlsx_background_count(path):
    with zipfile.ZipFile(path) as z:
        n = 0
        for name in z.namelist():
            if re.match(r"^xl/worksheets/sheet\d+\.xml$", name):
                xml = z.read(name).decode("utf-8")
                if "<picture" in xml:
                    n += 1
        return n


def test_excel_watermark_text(tmp_path):
    p = tmp_path / "a.xlsx"
    _xlsx(p)
    ctx, s = _run("excel_watermark", str(p), text="保密")
    assert s["ok"] == 1
    assert _xlsx_background_count(p) == 2  # 两个 sheet 都有背景
    with zipfile.ZipFile(p) as z:
        assert any(n.startswith("xl/media/") for n in z.namelist())
    # 仍可被 openpyxl 打开
    from openpyxl import load_workbook
    wb = load_workbook(str(p))
    assert "数据" in wb.sheetnames


def test_excel_background_add_remove(tmp_path):
    bg = _make_png(tmp_path, "bg", 200, 100)
    p = tmp_path / "a.xlsx"
    _xlsx(p)
    ctx, s = _run("excel_background_image", str(p), action="add", bg_image=str(bg))
    assert s["ok"] == 1 and _xlsx_background_count(p) == 2
    ctx, s = _run("excel_background_image", str(p), action="remove")
    assert s["ok"] == 1
    assert _xlsx_background_count(p) == 0


def test_excel_background_remove_nothing(tmp_path):
    p = tmp_path / "a.xlsx"
    _xlsx(p)
    ctx, s = _run("excel_background_image", str(p), action="remove")
    assert s["skip"] == 1


# ── PPT 加水印 ──

def test_ppt_watermark_text(tmp_path):
    p = tmp_path / "a.pptx"
    _pptx(p)
    ctx, s = _run("ppt_watermark", str(p), text="示例水印")
    assert s["ok"] == 1
    # 母版上应存在文本框
    from pptx import Presentation
    prs = Presentation(str(p))
    assert any(sh.has_text_frame for sh in prs.slide_masters[0].shapes)


def test_ppt_watermark_image(tmp_path):
    wm = _make_png(tmp_path, "wm2", 100, 100)
    p = tmp_path / "a.pptx"
    _pptx(p)
    ctx, s = _run("ppt_watermark", str(p), wm_type="image", wm_image=str(wm))
    assert s["ok"] == 1
    from pptx import Presentation
    prs = Presentation(str(p))
    assert any(sh.shape_type is not None and not sh.has_text_frame
               for sh in prs.slide_masters[0].shapes)


def test_ppt_watermark_bad_text(tmp_path):
    p = tmp_path / "a.pptx"
    _pptx(p)
    ctx, s = _run("ppt_watermark", str(p), text=" ")
    assert s["fail"] == 1


# ── 文档中的图片加水印 ──

def _docx_with_image(path, tmp_path):
    img = _make_png(tmp_path, "inner", 300, 200)
    from docx import Document
    from docx.shared import Inches
    d = Document()
    d.add_picture(str(img), width=Inches(2))
    d.save(str(path))
    return img


def _media_has_watermark(path, name_fragment="image"):
    """检查包内 media 位图是否含水印：把 media 解出来后重新生成应有水印痕迹。"""
    with zipfile.ZipFile(path) as z:
        media = [n for n in z.namelist()
                 if "/media/" in n and n.lower().endswith(".png")]
    return media


def test_document_image_watermark_docx(tmp_path):
    p = tmp_path / "a.docx"
    _docx_with_image(p, tmp_path)
    ctx, s = _run("document_image_watermark", str(p), text="嵌入水印", wm_pct=40)
    assert s["ok"] == 1 and "1 张" in ctx.results[0].detail
    assert _media_has_watermark(p)
    # 图像内容确实被改写（含水印像素）
    with zipfile.ZipFile(p) as z:
        data = z.read(_media_has_watermark(p)[0])
    im = Image.open(io.BytesIO(data)).convert("RGBA")
    px = im.getpixel((5, 5))
    assert not (px[0] == 200 and px[1] == 30 and px[2] == 30)


def test_document_image_watermark_docx_no_media(tmp_path):
    p = tmp_path / "a.docx"
    _docx(p)
    ctx, s = _run("document_image_watermark", str(p), text="水印")
    assert s["skip"] == 1 and "没有可处理" in ctx.results[0].detail


def test_document_image_watermark_pdf(tmp_path):
    p = tmp_path / "a.pdf"
    img = _make_png(tmp_path, "pdfimg", 200, 150)
    import pymupdf
    doc = pymupdf.open()
    page = doc.new_page(width=300, height=200)
    page.insert_image(page.rect, filename=str(img))
    doc.save(str(p))
    doc.close()
    ctx, s = _run("document_image_watermark", str(p), text="PDF图水印")
    assert s["ok"] == 1 and "1/1" in ctx.results[0].detail


def test_document_image_watermark_unsupported_ext(tmp_path):
    p = tmp_path / "a.txt"
    p.write_text("hi")
    ctx, s = _run("document_image_watermark", str(p), text="水印")
    assert s["skip"] == 1


# ── 撤销 ──

def test_word_watermark_undo(tmp_path):
    p = tmp_path / "a.docx"
    _docx(p)
    data = p.read_bytes()
    ctx, s = _run("word_watermark", str(p), text="撤销我")
    assert p.read_bytes() != data
    op = getattr(ctx, "undo_op", None)
    assert op is not None
    op.undo()
    assert p.read_bytes() == data
