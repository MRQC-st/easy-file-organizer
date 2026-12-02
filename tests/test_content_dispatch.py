"""B2 跨族分发 + 模板功能测试（replace_page / insert_page / 宏 / 二维码 / 查找替换 / Excel 规则 / 模板）。"""
import os
import zipfile

import pytest

from core.task_engine import run_task



def _run(fid, *paths, **params):
    from features.registry import get_feature
    ctx, s = run_task(get_feature(fid), list(paths), dict(params or {}))
    return ctx, s


def _mk_docx(p, paras, sections=False):
    from docx import Document
    from docx.enum.section import WD_SECTION_START
    d = Document()
    d.add_paragraph("Cover")
    for i, t in enumerate(paras):
        d.add_paragraph(t)
        if sections and i < len(paras) - 1:
            d.add_section(WD_SECTION_START.NEW_PAGE)
    d.save(p)


# ── replace_page（docx） ─────────────────────────────────────────

def test_replace_page_docx_delete(tmp_path):
    p = str(tmp_path / "d.docx")
    _mk_docx(p, ["A", "B", "C"], sections=True)
    ctx, s = _run("replace_page", p, pages="2", mode="delete")
    assert s["ok"] == 1, s
    from docx import Document
    texts = [q.text for q in Document(p).paragraphs]
    assert "B" not in texts and "A" in texts and "C" in texts


# ── replace_page（pdf 替换） ─────────────────────────────────────

def test_replace_page_pdf_replace(tmp_path):
    import features.content_pdf as cp
    pytest.skip("no pymupdf") if not cp.fitz else None
    fitz = cp.fitz
    p = str(tmp_path / "d.pdf")
    doc = fitz.open()
    for i in range(3):
        pg = doc.new_page()
        pg.insert_text(fitz.Point(72, 100), "Old %d" % i)
    doc.save(p)
    doc.close()
    src = str(tmp_path / "src.txt")
    with open(src, "w", encoding="utf-8") as f:
        f.write("NewPage1\nNewPage2\n")
    ctx, s = _run("replace_page", p, pages="2", mode="replace", source=src)
    assert s["ok"] == 1, s
    doc = fitz.open(p)
    t = "".join(pg.get_text() for pg in doc)
    assert "NewPage" in t and "Old 1" not in t
    doc.close()


# ── insert_page（pdf） ────────────────────────────────────────────

def test_insert_page_pdf(tmp_path):
    import features.content_pdf as cp
    pytest.skip("no pymupdf") if not cp.fitz else None
    fitz = cp.fitz
    p = str(tmp_path / "i.pdf")
    doc = fitz.open()
    for i in range(2):
        pg = doc.new_page()
        pg.insert_text(fitz.Point(72, 100), "P%d" % i)
    doc.save(p)
    doc.close()
    ctx, s = _run("insert_page", p, position=1)
    assert s["ok"] == 1, s
    doc = fitz.open(p)
    assert doc.page_count == 3
    doc.close()


# ── remove_office_macros ─────────────────────────────────────────

def test_remove_office_macros(tmp_path):
    src = str(tmp_path / "m.docm")
    _mk_docx(src, ["x"])
    # 造一个带 vbaProject 的 docm zip
    tmp = str(tmp_path / "raw.docm")
    with zipfile.ZipFile(src) as zin, zipfile.ZipFile(tmp, "w") as zout:
        for info in zin.infolist():
            if info.filename != "[Content_Types].xml":
                zout.writestr(info, zin.read(info.filename))
        zout.writestr("word/vbaProject.bin", b"\x00" * 8)
        ct = zin.read("[Content_Types].xml").decode()
        ct = ct.replace(
            "</Types>",
            '<Override PartName="/word/vbaProject.bin" '
            'ContentType="application/vnd.ms-office.vbaProject"/>')
        zout.writestr("[Content_Types].xml", ct)
    os.replace(tmp, src)
    ctx, s = _run("remove_office_macros", src)
    assert s["ok"] == 1, s
    with zipfile.ZipFile(src) as z:
        assert "word/vbaProject.bin" not in z.namelist()
        assert "vbaProject" not in z.read("[Content_Types].xml").decode()


# ── remove_qrcode（xlsx） ────────────────────────────────────────

def test_remove_qrcode_xlsx(tmp_path):
    from openpyxl import Workbook
    from openpyxl.drawing.image import Image as XLImage
    p = str(tmp_path / "q.xlsx")
    wb = Workbook()
    ws = wb.active
    ws["A1"] = "v"
    from PIL import Image as _PILImage
    png = str(tmp_path / "a.png")
    _PILImage.new("RGB", (8, 8), (255, 0, 0)).save(png)
    ws.add_image(XLImage(png), "B2")
    wb.save(p)
    ctx, s = _run("remove_qrcode", p)
    # 无真二维码（pyzbar 判不出）→ ok 0 张，不失败
    assert s["fail"] == 0, s
    from openpyxl import load_workbook
    assert len(load_workbook(p).active._images) == 1


# ── modify_file_content（text + docx + 正则） ────────────────────

def test_modify_file_content_text(tmp_path):
    p = str(tmp_path / "f.txt")
    with open(p, "w", encoding="utf-8") as f:
        f.write("aaa bbb aaa\n")
    ctx, s = _run("modify_file_content", p, find="aaa", replace="X")
    assert s["ok"] == 1, s
    assert open(p, encoding="utf-8").read() == "X bbb X\n"


def test_modify_file_content_docx_regex(tmp_path):
    p = str(tmp_path / "f.docx")
    _mk_docx(p, ["order 12345 done"])
    ctx, s = _run("modify_file_content", p, find=r"order \d+", replace="order NNN", regex=True)
    assert s["ok"] == 1, s
    from docx import Document
    texts = [q.text for q in Document(p).paragraphs]
    assert "order NNN done" in texts


# ── modify_content_from_excel ────────────────────────────────────

def test_modify_content_from_excel(tmp_path):
    from openpyxl import Workbook
    p = str(tmp_path / "f.txt")
    with open(p, "w", encoding="utf-8") as f:
        f.write("old-value\n")
    xls = str(tmp_path / "rules.xlsx")
    wb = Workbook()
    ws = wb.active
    ws.append(["find", "replace", "regex"])
    ws.append(["old-value", "new-value", "false"])
    wb.save(xls)
    ctx, s = _run("modify_content_from_excel", p, excel=xls)
    assert s["ok"] == 1, s
    assert open(p, encoding="utf-8").read() == "new-value\n"


# ── create_file_from_template（邮件合并） ───────────────────────

def test_create_file_from_template(tmp_path):
    from openpyxl import Workbook
    tpl = str(tmp_path / "tpl.docx")
    _mk_docx(tpl, ["Hello {{name}}", "Value: {{amount}}"])
    xls = str(tmp_path / "data.xlsx")
    wb = Workbook()
    ws = wb.active
    ws.append(["name", "amount"])
    ws.append(["Alice", "100"])
    ws.append(["Bob", "200"])
    wb.save(xls)
    outdir = str(tmp_path / "out")
    ctx, s = _run("create_file_from_template", tpl, template=tpl, excel=xls, outdir=outdir)
    assert s["ok"] == 1, s
    from docx import Document
    f1 = Document(os.path.join(outdir, "tpl_1.docx"))
    f2 = Document(os.path.join(outdir, "tpl_2.docx"))
    t1 = [q.text for q in f1.paragraphs]
    t2 = [q.text for q in f2.paragraphs]
    assert "Hello Alice" in t1 and "Value: 100" in t1
    assert "Hello Bob" in t2 and "Value: 200" in t2
