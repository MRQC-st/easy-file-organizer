"""B6「压缩解压」族测试 —— 7 个功能，经 run_task 走 B1 框架。"""
import os
import zipfile

import pytest

from features.registry import get_feature


def _run(fid, *paths, **params):
    from core.task_engine import run_task
    ctx, s = run_task(get_feature(fid), list(paths), dict(params or {}))
    return ctx, s


def _gbk_name_zip(path, name="文档.txt", content="内容"):
    """手工构造无 UTF-8 标志、文件名为 GBK 原始字节的 zip（stored 不压缩）。"""
    import struct
    import zlib
    raw = name.encode("gbk")
    data = content.encode("utf-8")
    crc = zlib.crc32(data) & 0xFFFFFFFF
    with open(str(path), "wb") as f:
        f.write(struct.pack("<4sHHHHHIIIHH", b"PK\x03\x04", 20, 0, 0, 0, 0,
                            crc, len(data), len(data), len(raw), 0))
        f.write(raw)
        f.write(data)
        off_cd = f.tell()
        f.write(struct.pack("<4sHHHHHHIIIHHHHHII", b"PK\x01\x02", 20, 20, 0, 0,
                            0, 0, crc, len(data), len(data), len(raw),
                            0, 0, 0, 0, 0, 0))  # 本地头偏移 = 0
        f.write(raw)
        off_end = f.tell()
        f.write(struct.pack("<4sHHHHIIH", b"PK\x05\x06", 0, 0, 1, 1,
                            off_end - off_cd, off_cd, 0))


def _make_docx(path, text="hello"):
    from docx import Document
    d = Document()
    d.add_paragraph(text)
    d.save(str(path))


def _make_xlsx(path):
    from openpyxl import Workbook
    wb = Workbook()
    wb.remove(wb.active)
    ws = wb.create_sheet("S1")
    ws["A1"] = "hi"
    wb.save(str(path))


def _make_pptx(path):
    from pptx import Presentation
    from pptx.util import Inches
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    slide.shapes.add_textbox(Inches(1), Inches(1), Inches(4), Inches(1)
                             ).text_frame.text = "hi"
    prs.save(str(path))


def _make_pdf(path, pages=1):
    import pymupdf
    doc = pymupdf.open()
    for i in range(pages):
        page = doc.new_page()
        page.insert_text((72, 72), "page %d" % i)
    doc.save(str(path))
    doc.close()


# ── Office 优化压缩 ──

@pytest.mark.parametrize("fid,maker,ext", [
    ("word_compress", _make_docx, ".docx"),
    ("excel_compress", _make_xlsx, ".xlsx"),
    ("ppt_compress", _make_pptx, ".pptx"),
])
def test_office_compress_roundtrip(tmp_path, fid, maker, ext):
    p = tmp_path / ("t" + ext)
    maker(p)
    old = os.path.getsize(p)
    with zipfile.ZipFile(p) as z:
        before = z.namelist()
    ctx, s = _run(fid, str(p))
    assert s["ok"] == 1
    # 结构合法：zip 可读且关键条目还在，条目顺序与压缩前一致
    with zipfile.ZipFile(p) as z:
        names = z.namelist()
    assert "[Content_Types].xml" in names
    assert names == before
    # 产物仍能被对应库打开
    if fid == "word_compress":
        from docx import Document
        Document(str(p))
    elif fid == "excel_compress":
        from openpyxl import load_workbook
        load_workbook(str(p))
    else:
        from pptx import Presentation
        Presentation(str(p))


def test_office_compress_wrong_ext_skipped(tmp_path):
    p = tmp_path / "a.docx"
    _make_docx(p)
    ctx, s = _run("excel_compress", str(p))
    assert s["skip"] == 1


# ── PDF 优化压缩 ──

def test_pdf_compress_keeps_pages(tmp_path):
    p = tmp_path / "a.pdf"
    _make_pdf(p, 2)
    ctx, s = _run("pdf_compress", str(p), img_quality=70, recompress_images=True)
    assert s["ok"] == 1
    import pymupdf
    doc = pymupdf.open(str(p))
    assert len(doc) == 2
    doc.close()


def test_pdf_compress_bad_quality(tmp_path):
    p = tmp_path / "a.pdf"
    _make_pdf(p)
    ctx, s = _run("pdf_compress", str(p), img_quality=200)
    assert s["fail"] == 1


# ── 文件/文件夹转压缩包 ──

def test_file_compress_zip(tmp_path):
    p = tmp_path / "a.txt"
    p.write_text("content", encoding="utf-8")
    ctx, s = _run("file_compress", str(p), format="zip")
    assert s["ok"] == 1
    out = tmp_path / "a.zip"
    assert out.exists()
    with zipfile.ZipFile(out) as z:
        assert z.namelist() == ["a.txt"]
        assert z.read("a.txt") == b"content"


def test_file_compress_7z(tmp_path):
    p = tmp_path / "a.txt"
    p.write_text("content", encoding="utf-8")
    ctx, s = _run("file_compress", str(p), format="7z")
    assert s["ok"] == 1
    out = tmp_path / "a.7z"
    assert out.exists()
    import py7zr
    with py7zr.SevenZipFile(out) as z:
        assert set(z.getnames()) == {"a.txt"}


def test_file_compress_unique_name(tmp_path):
    p = tmp_path / "a.txt"
    p.write_text("1", encoding="utf-8")
    (tmp_path / "a.zip").write_bytes(b"existing")
    ctx, s = _run("file_compress", str(p), format="zip")
    assert s["ok"] == 1
    assert (tmp_path / "a(1).zip").exists()
    assert (tmp_path / "a.zip").read_bytes() == b"existing"


def test_folder_compress_zip_recursive(tmp_path):
    folder = tmp_path / "proj"
    (folder / "sub").mkdir(parents=True)
    (folder / "a.txt").write_text("A", encoding="utf-8")
    (folder / "sub" / "b.txt").write_text("B", encoding="utf-8")
    ctx, s = _run("folder_compress", str(folder), format="zip")
    assert s["ok"] == 1
    out = tmp_path / "proj.zip"
    assert out.exists()
    with zipfile.ZipFile(out) as z:
        names = set(z.namelist())
    assert names == {"proj/a.txt", "proj/sub/b.txt"}


def test_folder_compress_7z_and_empty_skip(tmp_path):
    folder = tmp_path / "fx"
    folder.mkdir()
    (folder / "a.txt").write_text("A", encoding="utf-8")
    ctx, s = _run("folder_compress", str(folder), format="7z")
    assert s["ok"] == 1
    import py7zr
    with py7zr.SevenZipFile(tmp_path / "fx.7z") as z:
        assert set(z.getnames()) == {"fx/a.txt"}
    empty = tmp_path / "empty"
    empty.mkdir()
    ctx2, s2 = _run("folder_compress", str(empty))
    assert s2["skip"] == 1
    ctx3, s3 = _run("folder_compress", str(tmp_path / "nope"))
    assert s3["skip"] == 1


def test_folder_compress_rejects_file(tmp_path):
    p = tmp_path / "a.txt"
    p.write_text("x", encoding="utf-8")
    ctx, s = _run("folder_compress", str(p))
    assert s["skip"] == 1


# ── 解压 ──

def test_uncompress_zip_to_folder(tmp_path):
    src = tmp_path / "pkg.zip"
    with zipfile.ZipFile(src, "w") as z:
        z.writestr("pkg/a.txt", "A")
        z.writestr("pkg/sub/b.txt", "B")
    ctx, s = _run("file_uncompress", str(src))
    assert s["ok"] == 1
    dest = tmp_path / "pkg_解压"
    assert (dest / "pkg" / "a.txt").read_text(encoding="utf-8") == "A"
    assert (dest / "pkg" / "sub" / "b.txt").exists()


def test_uncompress_zip_gbk_names(tmp_path):
    # 无 UTF-8 标志 + GBK 文件名（中文 Windows 右键压缩的典型产物）
    src = tmp_path / "cn.zip"
    _gbk_name_zip(src)
    ctx, s = _run("file_uncompress", str(src))
    assert s["ok"] == 1
    dest = tmp_path / "cn_解压"
    assert (dest / "文档.txt").read_text(encoding="utf-8") == "内容"


def test_uncompress_zip_traversal_rejected(tmp_path):
    src = tmp_path / "evil.zip"
    with zipfile.ZipFile(src, "w") as z:
        z.writestr("../evil.txt", "boom")
    ctx, s = _run("file_uncompress", str(src))
    assert s["fail"] == 1 and "不安全" in ctx.results[0].detail
    assert not (tmp_path / "evil.txt").exists()


def test_uncompress_7z(tmp_path):
    src = tmp_path / "pkg.7z"
    import py7zr
    inner = tmp_path / "inner"
    inner.mkdir()
    (inner / "x.txt").write_text("X", encoding="utf-8")
    with py7zr.SevenZipFile(src, "w") as z:
        z.write(inner / "x.txt", arcname="x.txt")
    ctx, s = _run("file_uncompress", str(src))
    assert s["ok"] == 1
    assert (tmp_path / "pkg_解压" / "x.txt").read_text(encoding="utf-8") == "X"


def test_uncompress_unsupported_ext(tmp_path):
    p = tmp_path / "a.rar"
    p.write_bytes(b"rar!")
    ctx, s = _run("file_uncompress", str(p))
    assert s["skip"] == 1
