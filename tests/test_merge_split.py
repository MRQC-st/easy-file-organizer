"""B5「合并拆分」族测试 —— 13 功能，经 run_task 走 B1 框架。

覆盖：拆分粒度（行数/页数/Sheet数/节数/幻灯片数）、合并顺序与表头去重、
分组语义（多文件夹各自产出）、诚实边界（不足拆分 skip / 旧格式 skip）。
"""
import io
import os
import zipfile

import pytest

from features.registry import features_by_category, get_feature


def _run(fid, *paths, **params):
    from core.task_engine import run_task
    ctx, s = run_task(get_feature(fid), list(paths), dict(params or {}))
    return ctx, s


def _texts(pptx_path):
    """收 pptx 全部文本（跨 shape）。"""
    from pptx import Presentation
    out = []
    for slide in Presentation(str(pptx_path)).slides:
        for shape in slide.shapes:
            if shape.has_text_frame:
                out.append(shape.text_frame.text)
    return out


def _make_docx(path, para_groups):
    """按段组建多节 docx：每组之间插一个分节符。"""
    from docx import Document
    d = Document()
    for i, paras in enumerate(para_groups):
        if i:
            d.add_section()
        for t in paras:
            d.add_paragraph(t)
    d.save(str(path))


def _make_pptx(path, slide_texts, picture=None):
    from pptx import Presentation
    from pptx.util import Inches
    prs = Presentation()
    for t in slide_texts:
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        slide.shapes.add_textbox(Inches(1), Inches(1), Inches(4), Inches(1)
                                 ).text_frame.text = t
        if picture:
            slide.shapes.add_picture(str(picture), Inches(1), Inches(3))
    prs.save(str(path))


def _make_pdf(path, pages):
    try:
        import pymupdf as fitz
    except ImportError:
        import fitz
    doc = fitz.open()
    for i in range(pages):
        p = doc.new_page()
        p.insert_text(fitz.Point(72, 100), "page %d" % i, fontsize=11,
                      fontname="helv")
    doc.save(str(path))
    doc.close()


def _parts(dirpath, stem, ext):
    """按 _partNNN 命名收集拆分产物（升序）。"""
    names = sorted(n for n in os.listdir(dirpath)
                   if n.startswith(stem + "_part") and n.endswith(ext))
    return [os.path.join(dirpath, n) for n in names]


# ── 注册表 ──────────────────────────────────────────────────

def test_13_features_registered():
    cat = features_by_category().get("合并拆分", [])
    assert len(cat) == 13
    assert {f.id for f in cat} == {
        "word_split", "word_merge", "excel_split", "excel_merge",
        "csv_split", "csv_merge", "ppt_split", "ppt_merge",
        "pdf_split", "pdf_merge", "text_split", "text_merge", "image_merge"}


# ── 文本拆分 / 合并 ──────────────────────────────────────────

def test_text_split_by_lines(tmp_path):
    p = tmp_path / "a.txt"
    p.write_text("\n".join("L%d" % i for i in range(1, 11)) + "\n",
                 encoding="utf-8")
    ctx, s = _run("text_split", str(p), lines_per_file=3)
    assert s["ok"] == 1
    parts = _parts(tmp_path, "a", ".txt")
    assert len(parts) == 4
    assert open(parts[0], encoding="utf-8").read().splitlines() == \
        ["L1", "L2", "L3"]
    assert open(parts[3], encoding="utf-8").read().splitlines() == ["L10"]


def test_text_split_insufficient_skips(tmp_path):
    p = tmp_path / "a.txt"
    p.write_text("x\ny\n", encoding="utf-8")
    ctx, s = _run("text_split", str(p), lines_per_file=10)
    assert s["skip"] == 1 and not _parts(tmp_path, "a", ".txt")


def test_text_merge_groups_per_folder(tmp_path):
    d1 = tmp_path / "g1"; d1.mkdir()
    d2 = tmp_path / "g2"; d2.mkdir()
    (d1 / "1.txt").write_text("one", encoding="utf-8")
    (d1 / "2.txt").write_text("two", encoding="utf-8")
    (d2 / "3.txt").write_text("three", encoding="utf-8")
    (d2 / "4.txt").write_text("four", encoding="utf-8")
    ctx, s = _run("text_merge", str(d1), str(d2))
    assert s["ok"] == 4
    assert (d1 / "merged.txt").read_text(encoding="utf-8") == "one\ntwo"
    assert (d2 / "merged.txt").read_text(encoding="utf-8") == "three\nfour"


# ── CSV 拆分 / 合并 ──────────────────────────────────────────

def test_csv_split_keeps_header(tmp_path):
    import csv as _csv
    p = tmp_path / "a.csv"
    with open(p, "w", encoding="utf-8", newline="") as f:
        w = _csv.writer(f)
        w.writerow(["id", "name"])
        for i in range(1, 8):
            w.writerow([i, "n%d" % i])
    ctx, s = _run("csv_split", str(p), lines_per_file=3)
    assert s["ok"] == 1
    parts = _parts(tmp_path, "a", ".csv")
    assert len(parts) == 3
    rows = [list(_csv.reader(open(x, encoding="utf-8"))) for x in parts]
    assert rows[0][0] == ["id", "name"] and len(rows[0]) == 4
    assert rows[1][0] == ["id", "name"] and len(rows[1]) == 4
    assert rows[2][0] == ["id", "name"] and len(rows[2]) == 2   # 7 行 = 3+3+1


def test_csv_split_no_header(tmp_path):
    import csv as _csv
    p = tmp_path / "a.csv"
    p.write_text("1,a\n2,b\n3,c\n4,d\n", encoding="utf-8")
    ctx, s = _run("csv_split", str(p), lines_per_file=2, keep_header=False)
    parts = _parts(tmp_path, "a", ".csv")
    assert len(parts) == 2
    assert len(list(_csv.reader(open(parts[0], encoding="utf-8")))) == 2


def test_csv_merge_dedupe_header(tmp_path):
    import csv as _csv
    f1 = tmp_path / "1.csv"; f2 = tmp_path / "2.csv"
    f1.write_text("id,name\n1,a\n2,b\n", encoding="utf-8")
    f2.write_text("id,name\n3,c\n", encoding="utf-8")
    ctx, s = _run("csv_merge", str(f1), str(f2))
    assert s["ok"] == 2
    rows = list(_csv.reader(open(tmp_path / "merged.csv", encoding="utf-8")))
    assert rows == [["id", "name"], ["1", "a"], ["2", "b"], ["3", "c"]]
    # 关闭去重 → 保留第二份表头
    os.remove(tmp_path / "merged.csv")
    ctx, s = _run("csv_merge", str(f1), str(f2), dedupe_header=False)
    rows = list(_csv.reader(open(tmp_path / "merged.csv", encoding="utf-8")))
    assert len(rows) == 5


# ── PDF 拆分 / 合并 ──────────────────────────────────────────

def test_pdf_split_and_merge_roundtrip(tmp_path):
    try:
        import pymupdf as fitz
    except ImportError:
        import fitz
    from pypdf import PdfReader
    p = tmp_path / "a.pdf"
    _make_pdf(p, 5)
    ctx, s = _run("pdf_split", str(p), pages_per_file=2)
    assert s["ok"] == 1
    parts = _parts(tmp_path, "a", ".pdf")
    assert [len(PdfReader(x).pages) for x in parts] == [2, 2, 1]
    ctx, s = _run("pdf_merge", *parts)
    assert s["ok"] == 3
    merged = tmp_path / "merged.pdf"
    assert len(PdfReader(str(merged)).pages) == 5


def test_pdf_merge_grouped_by_folder(tmp_path):
    from pypdf import PdfReader
    d1 = tmp_path / "g"; d1.mkdir()
    _make_pdf(d1 / "1.pdf", 1)
    _make_pdf(d1 / "2.pdf", 2)
    ctx, s = _run("pdf_merge", str(d1))
    assert s["ok"] == 2
    assert len(PdfReader(str(d1 / "merged.pdf")).pages) == 3


# ── Excel 拆分 / 合并 ────────────────────────────────────────

def test_excel_split_by_sheets(tmp_path):
    from openpyxl import Workbook, load_workbook
    p = tmp_path / "a.xlsx"
    wb = Workbook()
    wb.remove(wb.active)
    for name in ["S1", "S2", "S3", "S4"]:
        ws = wb.create_sheet(name)
        ws["A1"] = name
    wb.save(p)
    ctx, s = _run("excel_split", str(p), split_mode="sheet", size=2)
    assert s["ok"] == 1
    parts = _parts(tmp_path, "a", ".xlsx")
    assert len(parts) == 2
    assert load_workbook(parts[0]).sheetnames == ["S1", "S2"]
    assert load_workbook(parts[1]).sheetnames == ["S3", "S4"]
    assert load_workbook(parts[1])["S4"]["A1"].value == "S4"


def test_excel_split_by_rows_keeps_header_and_style(tmp_path):
    from openpyxl import Workbook, load_workbook
    from openpyxl.styles import Font
    p = tmp_path / "a.xlsx"
    wb = Workbook()
    ws = wb.active
    ws.title = "data"
    ws.append(["id", "name"])
    ws["A1"].font = Font(bold=True)
    for i in range(1, 11):
        ws.append([i, "n%d" % i])
    wb.save(p)
    ctx, s = _run("excel_split", str(p), split_mode="row", size=4)
    assert s["ok"] == 1
    parts = _parts(tmp_path, "a", ".xlsx")
    assert len(parts) == 3      # 10 行 = 4+4+2
    wb1 = load_workbook(parts[0])
    assert wb1["data"].max_row == 5     # 表头 + 4 行
    assert wb1["data"]["A1"].value == "id"
    assert wb1["data"]["A1"].font.b     # 基础样式（加粗）随行复制
    assert load_workbook(parts[2])["data"].max_row == 3     # 表头 + 2 行


def test_excel_merge_renames_duplicate_sheets(tmp_path):
    from openpyxl import Workbook, load_workbook
    f1 = tmp_path / "1.xlsx"; f2 = tmp_path / "2.xlsx"
    wb = Workbook(); wb.active.title = "A"; wb["A"]["A1"] = "f1A"
    wb.save(f1)
    wb = Workbook(); wb.active.title = "A"; wb["A"]["A1"] = "f2A"
    wb.create_sheet("B"); wb["B"]["A1"] = "f2B"
    wb.save(f2)
    ctx, s = _run("excel_merge", str(f1), str(f2))
    assert s["ok"] == 2
    merged = load_workbook(tmp_path / "merged.xlsx")
    assert merged.sheetnames == ["A", "A(2)", "B"]
    assert merged["A"]["A1"].value == "f1A"
    assert merged["A(2)"]["A1"].value == "f2A"


# ── Word 拆分 / 合并 ────────────────────────────────────────

def test_word_split_by_sections(tmp_path):
    p = tmp_path / "a.docx"
    _make_docx(p, [["alpha-1", "alpha-2"], ["beta"], ["gamma"]])
    ctx, s = _run("word_split", str(p), sections_per_file=1)
    assert s["ok"] == 1
    parts = _parts(tmp_path, "a", ".docx")
    assert len(parts) == 3
    from docx import Document
    t1 = "\n".join(x.text for x in Document(parts[0]).paragraphs)
    t3 = "\n".join(x.text for x in Document(parts[2]).paragraphs)
    assert "alpha-1" in t1 and "gamma" not in t1
    assert "gamma" in t3 and "alpha-1" not in t3


def test_word_merge_via_docxcompose(tmp_path):
    f1 = tmp_path / "1.docx"; f2 = tmp_path / "2.docx"
    _make_docx(f1, [["one"], ["two"]])
    _make_docx(f2, [["three"]])
    ctx, s = _run("word_merge", str(f1), str(f2))
    assert s["ok"] == 2
    from docx import Document
    merged = "\n".join(x.text for x in
                       Document(str(tmp_path / "merged.docx")).paragraphs)
    assert "one" in merged and "three" in merged


def test_word_old_doc_rejected(tmp_path):
    p = tmp_path / "old.doc"
    p.write_bytes(b"fake")
    ctx, s = _run("word_merge", str(p))
    assert s["skip"] == 1


# ── PPT 拆分 / 合并 ──────────────────────────────────────────

def test_ppt_split_by_slides(tmp_path):
    p = tmp_path / "a.pptx"
    _make_pptx(p, ["s1", "s2", "s3", "s4"])
    ctx, s = _run("ppt_split", str(p), slides_per_file=2)
    assert s["ok"] == 1
    parts = _parts(tmp_path, "a", ".pptx")
    assert len(parts) == 2
    assert _texts(parts[0]) == ["s1", "s2"]
    assert _texts(parts[1]) == ["s3", "s4"]


def test_ppt_merge_copies_slides_and_media(tmp_path):
    from PIL import Image
    img = tmp_path / "pic.png"
    Image.new("RGB", (60, 40), "red").save(img)
    f1 = tmp_path / "1.pptx"; f2 = tmp_path / "2.pptx"
    _make_pptx(f1, ["A-1", "A-2"])
    _make_pptx(f2, ["B-1", "B-2"], picture=img)
    ctx, s = _run("ppt_merge", str(f1), str(f2))
    assert s["ok"] == 2
    out = tmp_path / "merged.pptx"
    texts = _texts(out)
    assert len(texts) == 4
    for t in ["A-1", "A-2", "B-1", "B-2"]:
        assert t in texts
    with zipfile.ZipFile(out) as z:
        names = z.namelist()
        slides = [n for n in names if n.startswith("ppt/slides/slide")
                  and n.endswith(".xml")]
        media = [n for n in names if n.startswith("ppt/media/")]
        assert len(slides) == 4
        assert len(media) >= 1     # 图片关联 parts 随页迁入
        # python-pptx 能完整打开（内容类型/关系一致性）
        prs = __import__("pptx").Presentation(str(out))
        assert len(prs.slides) == 4


def test_ppt_merge_three_files_order(tmp_path):
    f1 = tmp_path / "1.pptx"; f2 = tmp_path / "2.pptx"; f3 = tmp_path / "3.pptx"
    _make_pptx(f1, ["first"])
    _make_pptx(f2, ["second"])
    _make_pptx(f3, ["third"])
    ctx, s = _run("ppt_merge", str(f1), str(f2), str(f3))
    assert s["ok"] == 3
    assert _texts(tmp_path / "merged.pptx") == ["first", "second", "third"]


# ── 图片合并 ────────────────────────────────────────────────

def _png(path, w, h, color="red"):
    from PIL import Image
    Image.new("RGB", (w, h), color).save(str(path))


def test_image_merge_vertical(tmp_path):
    a = tmp_path / "a.png"; b = tmp_path / "b.png"
    _png(a, 10, 4); _png(b, 6, 8, "blue")
    ctx, s = _run("image_merge", str(a), str(b), layout="vertical")
    assert s["ok"] == 2
    from PIL import Image
    im = Image.open(tmp_path / "merged.png")
    assert im.size == (10, 12)      # 宽取最大、高求和


def test_image_merge_grid_and_formats(tmp_path):
    imgs = []
    for i in range(3):
        p = tmp_path / ("%d.png" % i)
        _png(p, 8, 6)
        imgs.append(str(p))
    ctx, s = _run("image_merge", *imgs, layout="grid", columns=2)
    assert s["ok"] == 3
    from PIL import Image
    im = Image.open(tmp_path / "merged.png")
    assert im.size == (16, 12)      # 2 列 × 2 行，单元格 8×6
    im.close()
    # jpg / pdf 输出
    os.remove(tmp_path / "merged.png")
    ctx, s = _run("image_merge", *imgs, layout="vertical", target="jpg")
    assert s["ok"] == 3 and (tmp_path / "merged.jpg").stat().st_size > 0
    os.remove(tmp_path / "merged.jpg")
    ctx, s = _run("image_merge", *imgs, layout="vertical", target="pdf")
    assert s["ok"] == 3
    assert (tmp_path / "merged.pdf").read_bytes()[:5] == b"%PDF-"


def test_image_merge_single_image_skips(tmp_path):
    a = tmp_path / "a.png"
    _png(a, 10, 4)
    ctx, s = _run("image_merge", str(a))
    assert s["skip"] == 1 and not (tmp_path / "merged.png").exists()


# ── 撤销账本（合并/拆分产物登记为可撤销删除） ────────────────

def test_merge_undo_deletes_created(tmp_path):
    f1 = tmp_path / "1.txt"; f2 = tmp_path / "2.txt"
    f1.write_text("a\n", encoding="utf-8")
    f2.write_text("b\n", encoding="utf-8")
    ctx, s = _run("text_merge", str(f1), str(f2))
    assert s["ok"] == 2
    assert ctx.undo_op is not None
    out = tmp_path / "merged.txt"
    assert out.exists()
    ctx.undo_op.undo()
    assert not out.exists()
