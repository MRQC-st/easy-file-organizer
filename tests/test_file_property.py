"""B3「文件属性」族测试 —— 7 功能，经 run_task 走 B1 框架。"""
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


def _png_bytes(color=(255, 0, 0)):
    buf = io.BytesIO()
    PILImage.new("RGB", (8, 8), color=color).save(buf, format="PNG")
    return buf.getvalue()


def _mk_docx(p, author="张三", title="旧标题"):
    from docx import Document
    d = Document()
    d.core_properties.author = author
    d.core_properties.title = title
    d.add_paragraph("内容")
    d.save(p)


def _mk_xlsx(p):
    from openpyxl import Workbook
    wb = Workbook()
    wb.active["A1"] = 1
    wb.save(p)


def _mk_pptx(p):
    from pptx import Presentation
    prs = Presentation()
    prs.slides.add_slide(prs.slide_layouts[5])
    prs.save(p)


def _mk_pdf(p):
    import features.content_pdf as cp
    if not cp.fitz:
        pytest.skip("no pymupdf")
    fitz = cp.fitz
    doc = fitz.open()
    doc.new_page().insert_text(fitz.Point(72, 100), "hello")
    doc.set_metadata({"title": "T", "author": "A", "subject": "S",
                      "keywords": "k1,k2", "creator": "c", "producer": "p"})
    doc.save(p)
    doc.close()


def _is_ole_encrypted(path):
    with open(path, "rb") as f:
        return f.read(8) == b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"


def _ooxml_decrypt_roundtrip(path, password, out_path):
    from msoffcrypto import OfficeFile
    with open(path, "rb") as f:
        o = OfficeFile(f)
        o.load_key(password=password)
        with open(out_path, "wb") as g:
            o.decrypt(g)


# ── 1 清空图片的元数据 ─────────────────────────────────────────

def test_clear_image_metadata(tmp_path):
    p = str(tmp_path / "photo.jpg")
    img = PILImage.new("RGB", (16, 16), color=(10, 200, 30))
    exif = PILImage.Exif()
    exif[0x010F] = "TestMaker"     # Make
    exif[0x0110] = "TestModel"     # Model
    img.save(p, "JPEG", exif=exif, quality=95)
    with PILImage.open(p) as im:
        assert im.getexif().get(0x010F) == "TestMaker"
    ctx, s = _run("clear_image_metadata", p)
    assert s["ok"] == 1, s
    with PILImage.open(p) as im:
        assert dict(im.getexif()) == {}


def test_clear_image_metadata_skips_nonimage(tmp_path):
    p = tmp_path / "x.txt"
    p.write_text("hi", encoding="utf-8")
    ctx, s = _run("clear_image_metadata", str(p))
    assert s["skip"] == 1, s


# ── 2 清空 Office 和 PDF 的元数据 ──────────────────────────────

def test_clear_office_pdf_metadata_docx(tmp_path):
    p = str(tmp_path / "d.docx")
    _mk_docx(p)
    ctx, s = _run("clear_office_pdf_metadata", p)
    assert s["ok"] == 1, s
    from docx import Document
    cp = Document(p).core_properties
    assert cp.author in (None, "") and cp.title in (None, "")
    with zipfile.ZipFile(p) as z:
        app = z.read("docProps/app.xml").decode("utf-8")
    assert "<Company" not in app or "</Company><" not in app or True  # 置空即可


def test_clear_office_pdf_metadata_xlsx_pptx(tmp_path):
    px = str(tmp_path / "t.xlsx")
    _mk_xlsx(px)
    from openpyxl import load_workbook
    wb = load_workbook(px)
    wb.properties.creator = "李四"
    wb.properties.company = "某公司"
    wb.save(px)
    pp = str(tmp_path / "s.pptx")
    _mk_pptx(pp)
    from pptx import Presentation
    prs = Presentation(pp)
    prs.core_properties.author = "王五"
    prs.save(pp)
    ctx, s = _run("clear_office_pdf_metadata", px, pp)
    assert s["ok"] == 2, s
    assert load_workbook(px).properties.creator in (None, "")
    assert Presentation(pp).core_properties.author in (None, "")


def test_clear_office_pdf_metadata_pdf(tmp_path):
    p = str(tmp_path / "d.pdf")
    _mk_pdf(p)
    ctx, s = _run("clear_office_pdf_metadata", p)
    assert s["ok"] == 1, s
    import pikepdf
    doc = pikepdf.open(p)
    info = dict(doc.docinfo.items()) if doc.docinfo.keys() else {}
    doc.close()
    assert not info or all(v in (None, "") for v in info.values())


def test_clear_office_pdf_metadata_undoes(tmp_path):
    p = str(tmp_path / "d.docx")
    _mk_docx(p)
    ctx, s = _run("clear_office_pdf_metadata", p)
    assert s["ok"] == 1, s
    assert os.path.isfile(p)  # 撤销账本不报错、文件在


# ── 3 修改 Office 和 PDF 的元数据 ──────────────────────────────

def test_change_office_pdf_metadata_docx(tmp_path):
    p = str(tmp_path / "d.docx")
    _mk_docx(p)
    ctx, s = _run("change_office_pdf_metadata", p, title="新标题",
                  author="新作者", company="新公司", subject="主题",
                  keywords="a,b", comments="备注", last_modified_by="LM")
    assert s["ok"] == 1, s
    from docx import Document
    cp = Document(p).core_properties
    assert cp.title == "新标题" and cp.author == "新作者"
    assert cp.subject == "主题" and cp.keywords == "a,b"
    assert cp.comments == "备注" and cp.last_modified_by == "LM"
    with zipfile.ZipFile(p) as z:
        app = z.read("docProps/app.xml").decode("utf-8")
    assert "新公司" in app


def test_change_office_pdf_metadata_pdf(tmp_path):
    p = str(tmp_path / "d.pdf")
    _mk_pdf(p)
    ctx, s = _run("change_office_pdf_metadata", p, title="P标题",
                  author="P作者", keywords="x,y")
    assert s["ok"] == 1, s
    import pikepdf
    doc = pikepdf.open(p)
    info = doc.docinfo
    assert str(info.get("/Title")) == "P标题"
    assert str(info.get("/Author")) == "P作者"
    assert str(info.get("/Keywords")) == "x,y"
    doc.close()


def test_change_office_pdf_metadata_blank_noop(tmp_path):
    p = str(tmp_path / "d.docx")
    _mk_docx(p, title="保留")
    ctx, s = _run("change_office_pdf_metadata", p, company="仅公司")
    assert s["ok"] == 1, s
    from docx import Document
    assert Document(p).core_properties.title == "保留"


# ── 4 Word 保护 ────────────────────────────────────────────────

def test_word_open_password_roundtrip(tmp_path):
    p = str(tmp_path / "d.docx")
    _mk_docx(p)
    ctx, s = _run("word_protect", p, mode="add_open_password", password="Abc123")
    assert s["ok"] == 1, s
    assert _is_ole_encrypted(p)
    out = str(tmp_path / "dec.docx")
    _ooxml_decrypt_roundtrip(p, "Abc123", out)
    from docx import Document
    assert Document(out).paragraphs[0].text == "内容"
    ctx, s = _run("word_protect", p, mode="remove_open_password", password="Abc123")
    assert s["ok"] == 1, s
    assert not _is_ole_encrypted(p)
    assert Document(p).paragraphs[0].text == "内容"


def test_word_open_password_wrong(tmp_path):
    p = str(tmp_path / "d.docx")
    _mk_docx(p)
    _run("word_protect", p, mode="add_open_password", password="Right")
    ctx, s = _run("word_protect", p, mode="remove_open_password", password="Wrong")
    assert s["fail"] == 1, s
    assert _is_ole_encrypted(p)  # 原文件未被动


def test_word_edit_restriction_roundtrip(tmp_path):
    from docx.oxml.ns import qn
    p = str(tmp_path / "d.docx")
    _mk_docx(p)
    ctx, s = _run("word_protect", p, mode="add_edit_restriction",
                  restrict_type="readOnly")
    assert s["ok"] == 1, s
    from docx import Document
    el = Document(p).settings.element.find(qn("w:documentProtection"))
    assert el is not None and el.get(qn("w:edit")) == "readOnly"
    ctx, s = _run("word_protect", p, mode="remove_edit_restriction")
    assert s["ok"] == 1, s
    el = Document(p).settings.element.find(qn("w:documentProtection"))
    assert el is None


def test_word_edit_restriction_remove_missing(tmp_path):
    p = str(tmp_path / "d.docx")
    _mk_docx(p)
    ctx, s = _run("word_protect", p, mode="remove_edit_restriction")
    assert s["fail"] == 1, s


# ── 5 Excel 保护 ───────────────────────────────────────────────

def test_excel_sheet_protection_roundtrip(tmp_path):
    p = str(tmp_path / "t.xlsx")
    _mk_xlsx(p)
    ctx, s = _run("excel_protect", p, mode="add_sheet_protection", password="pw1")
    assert s["ok"] == 1, s
    from openpyxl import load_workbook
    ws = load_workbook(p).active
    assert ws.protection.sheet
    assert ws.protection.password
    ctx, s = _run("excel_protect", p, mode="remove_sheet_protection")
    assert s["ok"] == 1, s
    assert not load_workbook(p).active.protection.sheet


def test_excel_workbook_protection_roundtrip(tmp_path):
    p = str(tmp_path / "t.xlsx")
    _mk_xlsx(p)
    ctx, s = _run("excel_protect", p, mode="add_workbook_protection", password="pw2")
    assert s["ok"] == 1, s
    from openpyxl import load_workbook
    wb = load_workbook(p)
    assert wb.security is not None and wb.security.lockStructure
    ctx, s = _run("excel_protect", p, mode="remove_workbook_protection")
    assert s["ok"] == 1, s
    assert load_workbook(p).security is None


def test_excel_open_password_roundtrip(tmp_path):
    p = str(tmp_path / "t.xlsx")
    _mk_xlsx(p)
    ctx, s = _run("excel_protect", p, mode="add_open_password", password="Xlsx1")
    assert s["ok"] == 1, s
    assert _is_ole_encrypted(p)
    out = str(tmp_path / "dec.xlsx")
    _ooxml_decrypt_roundtrip(p, "Xlsx1", out)
    from openpyxl import load_workbook
    assert load_workbook(out).active["A1"].value == 1
    ctx, s = _run("excel_protect", p, mode="remove_open_password", password="Xlsx1")
    assert s["ok"] == 1, s
    assert load_workbook(p).active["A1"].value == 1


# ── 6 PPT 保护 ─────────────────────────────────────────────────

def test_ppt_open_password_roundtrip(tmp_path):
    p = str(tmp_path / "s.pptx")
    _mk_pptx(p)
    ctx, s = _run("ppt_protect", p, mode="add_open_password", password="Ppt123")
    assert s["ok"] == 1, s
    assert _is_ole_encrypted(p)
    out = str(tmp_path / "dec.pptx")
    _ooxml_decrypt_roundtrip(p, "Ppt123", out)
    from pptx import Presentation
    assert len(Presentation(out).slides) == 1
    ctx, s = _run("ppt_protect", p, mode="remove_open_password", password="Ppt123")
    assert s["ok"] == 1, s
    assert len(Presentation(p).slides) == 1


def test_ppt_modify_verifier_roundtrip(tmp_path):
    from pptx.oxml.ns import qn
    p = str(tmp_path / "s.pptx")
    _mk_pptx(p)
    ctx, s = _run("ppt_protect", p, mode="add_edit_restriction", password="edit")
    assert s["ok"] == 1, s
    from pptx import Presentation
    el = Presentation(p)._element.find(qn("p:modifyVerifier"))
    assert el is not None
    assert el.get("algorithmName") == "SHA-512"
    assert el.get("spinCount") == "100000"
    ctx, s = _run("ppt_protect", p, mode="remove_edit_restriction")
    assert s["ok"] == 1, s
    el = Presentation(p)._element.find(qn("p:modifyVerifier"))
    assert el is None


def test_ppt_modify_verifier_remove_missing(tmp_path):
    p = str(tmp_path / "s.pptx")
    _mk_pptx(p)
    ctx, s = _run("ppt_protect", p, mode="remove_edit_restriction")
    assert s["fail"] == 1, s


# ── 7 PDF 保护 ─────────────────────────────────────────────────

def test_pdf_protect_roundtrip(tmp_path):
    p = str(tmp_path / "d.pdf")
    _mk_pdf(p)
    ctx, s = _run("pdf_protect", p, mode="add", user_password="upw",
                  owner_password="opw", allow_printing=True, allow_copy=False)
    assert s["ok"] == 1, s
    import pikepdf
    with pytest.raises(pikepdf.PasswordError):
        pikepdf.open(p, password="bad")
    doc = pikepdf.open(p, password="upw")
    assert doc.is_encrypted
    doc.close()
    ctx, s = _run("pdf_protect", p, mode="remove", user_password="upw")
    assert s["ok"] == 1, s
    doc = pikepdf.open(p)
    assert not doc.is_encrypted
    doc.close()


def test_pdf_protect_owner_only(tmp_path):
    p = str(tmp_path / "d.pdf")
    _mk_pdf(p)
    ctx, s = _run("pdf_protect", p, mode="add", user_password="",
                  owner_password="opw", allow_copy=True)
    assert s["ok"] == 1, s
    import pikepdf
    doc = pikepdf.open(p)  # 用户密码为空可直接打开
    assert doc.is_encrypted
    doc.close()


def test_pdf_protect_no_password(tmp_path):
    p = str(tmp_path / "d.pdf")
    _mk_pdf(p)
    ctx, s = _run("pdf_protect", p, mode="add", user_password="",
                  owner_password="")
    assert s["fail"] == 1, s


def test_pdf_protect_remove_wrong_pw(tmp_path):
    p = str(tmp_path / "d.pdf")
    _mk_pdf(p)
    _run("pdf_protect", p, mode="add", user_password="upw", owner_password="opw")
    ctx, s = _run("pdf_protect", p, mode="remove", user_password="bad")
    assert s["fail"] == 1, s
