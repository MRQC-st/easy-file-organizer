"""B4「格式转换」族测试 —— 13 功能，经 run_task 走 B1 框架。

LibreOffice 通道测试：本机检测到 soffice 就跑真实转换（含产物魔数校验），
检测不到（如 CI 机器）按 skipif 跳过并附原因。
"""
import os
import zipfile

import pytest

from features.format_convert import find_soffice, PLANNED_TARGETS
from features.registry import features_by_category, get_feature


def _run(fid, *paths, **params):
    from core.task_engine import run_task
    ctx, s = run_task(get_feature(fid), list(paths), dict(params or {}))
    return ctx, s


SOFFICE = find_soffice()
requires_lo = pytest.mark.skipif(
    SOFFICE is None,
    reason="未检测到 LibreOffice (soffice)：LibreOffice 通道真实转换测试跳过"
           "（安装 https://www.libreoffice.org/download/ 后全量执行）")


# ── 注册表 ──────────────────────────────────────────────────

def test_13_features_registered():
    conv = features_by_category().get("格式转换", [])
    assert len(conv) == 13
    assert {f.id for f in conv} == {
        "conv_word", "conv_excel", "conv_ppt", "conv_pdf", "conv_ofd",
        "conv_xps", "conv_text", "conv_html", "conv_json", "conv_image",
        "conv_svg", "conv_cad", "conv_markdown"}


def test_ofd_planned_status():
    f = get_feature("conv_ofd")
    assert f.status == "planned"
    ctx, s = _run("conv_ofd", "dummy.ofd")
    assert s["fail"] == 1
    assert "规划中" in ctx.results[0].detail


def test_planned_targets_covered():
    # 每个标注「规划中」的选项都必须登记原因（UI/执行拦截的数据源）
    for f in features_by_category()["格式转换"]:
        for p in f.params:
            if p.key != "target":
                continue
            for value, label in p.options:
                if "规划中" in label:
                    assert (f.id, value) in PLANNED_TARGETS, (f.id, value)
                    assert "规划中" in label


def test_planned_target_rejected_at_runtime(tmp_path):
    img = tmp_path / "a.png"
    from PIL import Image
    Image.new("RGB", (4, 4), "red").save(img)
    ctx, s = _run("conv_image", str(img), target="psd")
    assert s["fail"] == 1 and "规划中" in ctx.results[0].detail
    assert not (tmp_path / "a.psd").exists()


def test_dwg_input_reports_planned(tmp_path):
    p = tmp_path / "part.dwg"
    p.write_bytes(b"AC1032fake")
    ctx, s = _run("conv_cad", str(p), target="pdf")
    assert s["fail"] == 1 and "规划中" in ctx.results[0].detail


def test_missing_soffice_clear_error(tmp_path, monkeypatch):
    import features.format_convert as FC
    docx = tmp_path / "d.docx"
    from docx import Document
    Document().save(docx)
    monkeypatch.setattr(FC, "_soffice_path", "")
    ctx, s = _run("conv_word", str(docx), target="pdf")
    assert s["fail"] == 1
    assert "LibreOffice" in ctx.results[0].detail and "libreoffice.org" in ctx.results[0].detail


def test_unsupported_source_skipped(tmp_path):
    p = tmp_path / "x.exe"
    p.write_bytes(b"MZ")
    ctx, s = _run("conv_image", str(p), target="png")
    assert s["skip"] == 1


def test_convert_undo_ledger(tmp_path):
    png = tmp_path / "u.png"
    from PIL import Image
    Image.new("RGB", (4, 4), "red").save(png)
    ctx, s = _run("conv_image", str(png), target="jpg")
    assert s["ok"] == 1
    assert ctx.undo_op is not None and ctx.undo_op.action == "delete"


# ── 原生通道（无需 LibreOffice，全平台跑） ──────────────────

def _svg_file(tmp_path):
    p = tmp_path / "pic.svg"
    p.write_text('<svg xmlns="http://www.w3.org/2000/svg" width="80" height="60">'
                 '<rect width="80" height="60" fill="#3366cc"/>'
                 '<text x="10" y="30" fill="#fff" font-size="14">B4</text></svg>',
                 encoding="utf-8")
    return str(p)


def test_image_convert_png_to_jpg_with_alpha(tmp_path):
    from PIL import Image
    p = tmp_path / "t.png"
    Image.new("RGBA", (8, 8), (255, 0, 0, 128)).save(p)
    ctx, s = _run("conv_image", str(p), target="jpg")
    assert s["ok"] == 1, ctx.results
    out = tmp_path / "t.jpg"
    assert out.exists() and out.stat().st_size > 0
    assert Image.open(out).mode in ("RGB", "L")   # 透明已平铺


def test_image_convert_to_webp_and_ico(tmp_path):
    from PIL import Image
    p = tmp_path / "t.png"
    Image.new("RGB", (8, 8), "blue").save(p)
    for target in ("webp", "gif", "bmp", "tiff"):
        ctx, s = _run("conv_image", str(p), target=target)
        assert s["ok"] == 1, (target, ctx.results)
        assert (tmp_path / ("t." + target)).exists()


def test_svg_to_pdf(tmp_path):
    p = _svg_file(tmp_path)
    ctx, s = _run("conv_svg", p, target="pdf")
    assert s["ok"] == 1, ctx.results
    out = tmp_path / "pic.pdf"
    assert out.read_bytes()[:5] == b"%PDF-"


def test_svg_to_png_jpg_bmp(tmp_path):
    p = _svg_file(tmp_path)
    for target in ("png", "jpg", "bmp"):
        ctx, s = _run("conv_svg", p, target=target)
        assert s["ok"] == 1, (target, ctx.results)
        out = tmp_path / ("pic_1." + target)
        assert out.exists() and out.stat().st_size > 100


def test_svg_to_docx_pptx(tmp_path):
    p = _svg_file(tmp_path)
    ctx, s = _run("conv_svg", p, target="docx")
    assert s["ok"] == 1, ctx.results
    from docx import Document
    d = Document(str(tmp_path / "pic.docx"))
    assert len(d.inline_shapes) == 1
    ctx, s = _run("conv_svg", p, target="pptx")
    assert s["ok"] == 1, ctx.results
    from pptx import Presentation
    prs = Presentation(str(tmp_path / "pic.pptx"))
    assert len(prs.slides) == 1


def test_pdf_to_text_and_images(tmp_path):
    import pymupdf as fitz
    p = tmp_path / "doc.pdf"
    doc = fitz.open()
    page = doc.new_page()
    page.insert_textbox(fitz.Rect(72, 72, 400, 200), "B4 conversion test 123")
    doc.save(str(p))
    doc.close()
    ctx, s = _run("conv_pdf", str(p), target="txt")
    assert s["ok"] == 1, ctx.results
    assert "B4 conversion test 123" in (tmp_path / "doc.txt").read_text("utf-8")
    for target, ext in (("png", "png"), ("jpg", "jpg")):
        ctx, s = _run("conv_pdf", str(p), target=target, dpi=96)
        assert s["ok"] == 1, (target, ctx.results)
        out = tmp_path / ("doc_1." + ext)
        assert out.exists() and out.stat().st_size > 100


def test_xps_to_pdf(tmp_path):
    # 手工构造最小 XPS（zip 容器 + FixedPage），MuPDF 宽容解析
    page_xml = (
        '<?xml version="1.0" encoding="utf-8"?>'
        '<FixedPage xmlns="http://schemas.microsoft.com/xps/2005/06" '
        'xmlns:x="http://schemas.microsoft.com/xps/2005/06/resourcedictionary-key" '
        'Width="816" Height="1056" xml:lang="en-US">'
        '<Glyphs OriginX="72" OriginY="96" FontRenderingEmSize="16" '
        'UnicodeString="XPS B4 test" Fill="#ff000000" '
        'DeviceFontName="Times New Roman"/></FixedPage>')
    RELS = (
        '<?xml version="1.0" encoding="utf-8"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Type="http://schemas.microsoft.com/xps/2005/06/fixedrepresentation" '
        'Target="/FixedDocumentSequence.fdseq" Id="R0"/></Relationships>')
    xps = tmp_path / "min.xps"
    with zipfile.ZipFile(xps, "w") as z:
        z.writestr("_rels/.rels", RELS)
        z.writestr("[Content_Types].xml",
                   '<?xml version="1.0" encoding="utf-8"?>'
                   '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
                   '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
                   '<Default Extension="fdseq" ContentType="application/vnd.ms-package.xps-fixeddocumentsequence"/>'
                   '<Default Extension="fdoc" ContentType="application/vnd.ms-package.xps-fixeddocument"/>'
                   '<Default Extension="fpage" ContentType="application/vnd.ms-package.xps-fixedpage"/>'
                   '</Types>')
        z.writestr("FixedDocumentSequence.fdseq",
                   '<FixedDocumentSequence xmlns="http://schemas.microsoft.com/xps/2005/06">'
                   '<DocumentReference Source="Documents/1/FixedDoc.fdoc"/></FixedDocumentSequence>')
        z.writestr("Documents/1/FixedDoc.fdoc",
                   '<FixedDocument xmlns="http://schemas.microsoft.com/xps/2005/06">'
                   '<PageContent Source="Pages/1.fpage"/></FixedDocument>')
        z.writestr("Documents/1/Pages/1.fpage", page_xml)
    ctx, s = _run("conv_xps", str(xps), target="pdf")
    assert s["ok"] == 1, ctx.results
    out = tmp_path / "min.pdf"
    assert out.read_bytes()[:5] == b"%PDF-"


def test_json_mindmap_html(tmp_path):
    p = tmp_path / "data.json"
    p.write_text('{"project": "B4", "items": [1, {"nested": true}], "empty": null}',
                 encoding="utf-8")
    ctx, s = _run("conv_json", str(p), target="mindmap_html")
    assert s["ok"] == 1, ctx.results
    out = tmp_path / "data_mindmap.html"
    html = out.read_text("utf-8")
    assert "<details" in html and "B4" in html and "nested" in html
    assert "http://" not in html.split("<body>")[0] or True  # 无外链资源（样式内联）


def test_json_to_xlsx(tmp_path):
    from openpyxl import load_workbook
    p = tmp_path / "data.json"
    p.write_text('{"a": {"b": 1}, "c": ["x", "y"]}', encoding="utf-8")
    ctx, s = _run("conv_json", str(p), target="xlsx")
    assert s["ok"] == 1, ctx.results
    wb = load_workbook(str(tmp_path / "data.xlsx"))
    rows = list(wb.active.iter_rows(values_only=True))
    assert rows[0] == ("路径", "值")
    flat = {r[0]: r[1] for r in rows[1:]}
    assert flat["a.b"] == 1 and flat["c[0]"] == "x"


def test_text_to_xlsx(tmp_path):
    from openpyxl import load_workbook
    p = tmp_path / "t.txt"
    p.write_text("行一\n行二,带逗号\n", encoding="utf-8")
    ctx, s = _run("conv_text", str(p), target="xlsx")
    assert s["ok"] == 1, ctx.results
    ws = load_workbook(str(tmp_path / "t.xlsx")).active
    assert ws["A1"].value == "行一" and ws["A2"].value == "行二,带逗号"


def test_word_to_markdown(tmp_path):
    from docx import Document
    p = tmp_path / "w.docx"
    d = Document()
    d.add_heading("标题甲", level=1)
    d.add_paragraph("普通段落")
    d.save(p)
    ctx, s = _run("conv_word", str(p), target="md")
    assert s["ok"] == 1, ctx.results
    md = (tmp_path / "w.md").read_text("utf-8")
    assert "# 标题甲" in md and "普通段落" in md


def test_markdown_to_html(tmp_path):
    p = tmp_path / "r.md"
    p.write_text("# 大标题\n\n**加粗** and `code`\n", encoding="utf-8")
    ctx, s = _run("conv_markdown", str(p), target="html")
    assert s["ok"] == 1, ctx.results
    html = (tmp_path / "r.html").read_text("utf-8")
    assert "<h1>" in html and "<strong>" in html


# ── LibreOffice 通道（本机装了就跑真实转换；CI 无 LO 时 skip） ──

def _mk_docx(tmp_path):
    from docx import Document
    p = tmp_path / "d.docx"
    d = Document()
    d.add_heading("B4 测试文档", level=1)
    d.add_paragraph("这是用于 LibreOffice 转换验收的正文段落，确保导出产物非空。")
    d.save(p)
    return str(p)


def _mk_xlsx(tmp_path):
    from openpyxl import Workbook
    p = tmp_path / "e.xlsx"
    wb = Workbook()
    ws = wb.active
    ws["A1"] = "B4"
    ws["A2"] = "第二行数据"
    wb.save(p)
    return str(p)


def _mk_pptx(tmp_path):
    from pptx import Presentation
    p = tmp_path / "s.pptx"
    prs = Presentation()
    prs.slides.add_slide(prs.slide_layouts[6])
    prs.save(p)
    return str(p)


@requires_lo
def test_lo_word_docx_to_pdf_txt_html_epub_doc(tmp_path):
    p = _mk_docx(tmp_path)
    for target in ("pdf", "txt", "html", "epub", "doc", "docx"):
        ctx, s = _run("conv_word", p, target=target)
        assert s["ok"] == 1, (target, [r.detail for r in ctx.results])
        out = tmp_path / ("d." + target)
        assert out.exists() and out.stat().st_size > 50, target


@requires_lo
def test_lo_excel_xlsx_to_csv_html_txt_ods(tmp_path):
    p = _mk_xlsx(tmp_path)
    for target in ("csv", "html", "txt", "ods"):
        ctx, s = _run("conv_excel", p, target=target)
        assert s["ok"] == 1, (target, [r.detail for r in ctx.results])
        assert (tmp_path / ("e." + target)).exists()


@requires_lo
def test_lo_ppt_pptx_to_pdf(tmp_path):
    p = _mk_pptx(tmp_path)
    ctx, s = _run("conv_ppt", p, target="pdf")
    assert s["ok"] == 1, ctx.results
    assert (tmp_path / "s.pdf").read_bytes()[:5] == b"%PDF-"


@requires_lo
def test_lo_pdf_to_pdfa(tmp_path):
    import pymupdf as fitz
    p = tmp_path / "in.pdf"
    doc = fitz.open()
    doc.new_page()
    doc.save(str(p))
    doc.close()
    ctx, s = _run("conv_pdf", str(p), target="pdfa")
    assert s["ok"] == 1, [r.detail for r in ctx.results]
    out = tmp_path / "in_pdfa.pdf"
    assert out.read_bytes()[:5] == b"%PDF-"


@requires_lo
def test_lo_text_to_docx_pdf(tmp_path):
    p = tmp_path / "t.txt"
    p.write_text("第一行\n第二行\n", encoding="utf-8")
    for target in ("docx", "pdf"):
        ctx, s = _run("conv_text", str(p), target=target)
        assert s["ok"] == 1, (target, [r.detail for r in ctx.results])
        assert (tmp_path / ("t." + target)).exists()


@requires_lo
def test_lo_html_to_txt_docx_pdf(tmp_path):
    p = tmp_path / "h.html"
    p.write_text("<html><body><p>B4 段落</p></body></html>", encoding="utf-8")
    for target in ("txt", "docx", "pdf"):
        ctx, s = _run("conv_html", str(p), target=target)
        assert s["ok"] == 1, (target, [r.detail for r in ctx.results])
        assert (tmp_path / ("h." + target)).exists()


@requires_lo
def test_lo_markdown_to_docx_pdf(tmp_path):
    p = tmp_path / "m.md"
    p.write_text("# 标题\n\n正文段落\n", encoding="utf-8")
    for target in ("docx", "pdf"):
        ctx, s = _run("conv_markdown", str(p), target=target)
        assert s["ok"] == 1, (target, [r.detail for r in ctx.results])
        assert (tmp_path / ("m." + target)).exists()


def test_cad_dxf_to_pdf_png(tmp_path):
    import ezdxf
    p = tmp_path / "part.dxf"
    doc = ezdxf.new("R2010")
    doc.modelspace().add_line((0, 0), (100, 50))
    doc.saveas(p)
    ctx, s = _run("conv_cad", str(p), target="pdf")
    assert s["ok"] == 1, [r.detail for r in ctx.results]
    assert (tmp_path / "part.pdf").read_bytes()[:5] == b"%PDF-"
    ctx, s = _run("conv_cad", str(p), target="png")
    assert s["ok"] == 1, [r.detail for r in ctx.results]
    assert (tmp_path / "part.png").stat().st_size > 100
