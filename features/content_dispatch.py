"""跨族分发功能 —— 页级操作 / Office 宏 / 二维码 / 查找替换（6 个功能）。

- replace_page / insert_page：按扩展名分发到 Word / PPT / PDF 的页级 handler。
- remove_office_macros：纯 zip 手术删除 vbaProject 宏部件（支持 docm/xlsm/pptm）。
- remove_qrcode：pyzbar 检测二维码图片并删除（Word/Excel/PPT/PDF）。
- modify_file_content / modify_content_from_excel：跨格式查找替换（精确/正则）。
"""

import io
import os
import re
import shutil
import zipfile

from features.registry import (
    Feature, Param, register,
    MODE_FILES,
    PARAM_TEXT, PARAM_INT, PARAM_BOOL, PARAM_CHOICE, PARAM_FILE,
)
from features.content_common import RunUndo, save_inplace

CATEGORY = "文件内容"

DOCX_EXTS = [".docx"]
XLSX_EXTS = [".xlsx"]
PPTX_EXTS = [".pptx"]
PDF_EXTS = [".pdf"]
TEXT_EXTS = [".txt", ".csv", ".log", ".md"]
ALL_EXTS = DOCX_EXTS + XLSX_EXTS + PPTX_EXTS + PDF_EXTS + TEXT_EXTS


def _qr_decode(blob):
    """图片字节里是否含二维码。pyzbar 缺失返回 None（未知）。"""
    try:
        from PIL import Image
        from pyzbar.pyzbar import decode as _decode
        img = Image.open(io.BytesIO(blob))
        return bool(_decode(img))
    except Exception:
        return None


def _apply_rules_to_text(text, find, replace, use_regex):
    if use_regex:
        try:
            return re.sub(find, replace, text)
        except re.error:
            return None
    return text.replace(find, replace)


# ════════ 1. 删除或替换指定页（跨族） ════════

def _run_replace_page(ctx):
    from features.content_word import word_page_replace
    from features.content_ppt import ppt_page_replace
    from features.content_pdf import pdf_page_replace
    pages = str(ctx.params.get("pages", "") or "")
    mode = str(ctx.params.get("mode", "delete") or "delete")
    source = str(ctx.params.get("source", "") or "")
    undo = RunUndo(ctx, "删除/替换指定页")
    word_changed = False
    changed = False
    for path in ctx.paths:
        ctx.check_cancel()
        ext = os.path.splitext(path)[1].lower()
        if not os.path.isfile(path):
            continue
        if ext == ".docx":
            ok, detail = word_page_replace(ctx, path, pages, mode, source, undo)
            word_changed = word_changed or ok
        elif ext == ".pptx":
            ok, detail = ppt_page_replace(ctx, path, pages, mode, source)
        elif ext == ".pdf":
            ok, detail = pdf_page_replace(ctx, path, pages, mode, source)
        else:
            ctx.skip(path, "仅支持 Word/PPT/PDF")
            continue
        if ok:
            changed = True
            ctx.ok(path, detail)
        else:
            ctx.fail(path, detail)
    undo.finalize(changed=word_changed or changed)


register(Feature(
    id="replace_page",
    name="删除或替换指定页",
    category=CATEGORY,
    desc="批量删除文档中的指定页或将文档中的指定页替换为新内容，支持 Word、PPT 和 PDF。",
    input_mode=MODE_FILES,
    accepted_exts=DOCX_EXTS + PPTX_EXTS + PDF_EXTS,
    params=[
        Param("pages", "页码（1-based，逗号分隔）", PARAM_TEXT, ""),
        Param("mode", "操作", PARAM_CHOICE, "delete",
              options=[("delete", "删除"), ("replace", "替换为新内容")]),
        Param("source", "新内容文件（替换模式，文本/PDF）", PARAM_FILE, ""),
    ],
    run=_run_replace_page,
))


# ════════ 2. 指定位置插入页（跨族） ════════

def _run_insert_page(ctx):
    from features.content_word import word_page_insert
    from features.content_ppt import ppt_page_insert
    from features.content_pdf import pdf_page_insert
    pos = ctx.params.get("position", 1)
    source = str(ctx.params.get("source", "") or "")
    undo = RunUndo(ctx, "插入指定页")
    word_changed = False
    changed = False
    for path in ctx.paths:
        ctx.check_cancel()
        ext = os.path.splitext(path)[1].lower()
        if not os.path.isfile(path):
            continue
        if ext == ".docx":
            ok, detail = word_page_insert(ctx, path, pos, source, undo)
            word_changed = word_changed or ok
        elif ext == ".pptx":
            ok, detail = ppt_page_insert(ctx, path, pos, source)
        elif ext == ".pdf":
            ok, detail = pdf_page_insert(ctx, path, pos, source)
        else:
            ctx.skip(path, "仅支持 Word/PPT/PDF")
            continue
        if ok:
            changed = True
            ctx.ok(path, detail)
        else:
            ctx.fail(path, detail)
    undo.finalize(changed=word_changed or changed)


register(Feature(
    id="insert_page",
    name="在指定位置插入页",
    category=CATEGORY,
    desc="批量在 Word、PPT 和 PDF 文件的指定位置插入页。",
    input_mode=MODE_FILES,
    accepted_exts=DOCX_EXTS + PPTX_EXTS + PDF_EXTS,
    params=[
        Param("position", "位置（1-based；0=开头）", PARAM_INT, 0),
        Param("source", "新页内容文件（可选，文本/PDF）", PARAM_FILE, ""),
    ],
    run=_run_insert_page,
))


# ════════ 3. 删除 Office 宏 ════════

_MACRO_PARTS = ("vbaproject.bin",)
_VBA_RELS = ("vbaProject",)


def _strip_macros_zip(path):
    """纯 zip 手术：删 vbaProject.bin + ContentTypes override + rels 中的宏关系。"""
    tmp = path + ".__efe_macro_tmp__"
    removed = 0
    with zipfile.ZipFile(path) as zin:
        names = zin.namelist()
        with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
            for info in zin.infolist():
                base = os.path.basename(info.filename).lower()
                if base in _MACRO_PARTS:
                    removed += 1
                    continue
                data = zin.read(info.filename)
                if info.filename == "[Content_Types].xml":
                    text = data.decode("utf-8", errors="replace")
                    for part in _MACRO_PARTS:
                        text = re.sub(
                            r'<Override[^>]*PartName="[^"]*%s"[^>]*/>' % re.escape(part),
                            "", text, flags=re.IGNORECASE)
                    data = text.encode("utf-8")
                if info.filename.endswith(".rels"):
                    text = data.decode("utf-8", errors="replace")
                    for rel in _VBA_RELS:
                        text = re.sub(
                            r'<Relationship[^>]*Type="[^"]*%s"[^>]*/>' % re.escape(rel),
                            "", text, flags=re.IGNORECASE)
                    data = text.encode("utf-8")
                zout.writestr(info, data)
    return tmp, removed


def _run_remove_office_macros(ctx):
    undo = RunUndo(ctx, "删除 Office 宏")
    changed = False
    for path in ctx.paths:
        ctx.check_cancel()
        ext = os.path.splitext(path)[1].lower()
        if ext not in (".docm", ".xlsm", ".pptm", ".docx", ".xlsx", ".pptx"):
            ctx.skip(path, "仅支持 Office 文件")
            continue
        if ext in (".docx", ".xlsx", ".pptx"):
            ctx.skip(path, "该格式不含宏，无需处理")
            continue
        try:
            tmp, n = _strip_macros_zip(path)
        except Exception as e:
            ctx.fail(path, "宏删除失败: %s" % e)
            continue
        if n:
            ok = save_inplace(ctx, undo, path, lambda p: shutil.copyfile(tmp, p))
            if ok:
                changed = True
                ctx.ok(path, "已删除宏（%d 个部件）" % n)
        else:
            try:
                os.remove(tmp)
            except OSError:
                pass
            ctx.fail(path, "未找到宏部件")
    undo.finalize(changed=changed)


register(Feature(
    id="remove_office_macros",
    name="删除 Office 宏",
    category=CATEGORY,
    desc="批量删除 Word、Excel、PPT 文件中的宏（.docm/.xlsm/.pptm 的 vbaProject 部件）。",
    input_mode=MODE_FILES,
    accepted_exts=[".docm", ".xlsm", ".pptm", ".docx", ".xlsx", ".pptx"],
    run=_run_remove_office_macros,
))


# ════════ 4. 删除二维码图片（Office + PDF） ════════

def _qr_docx(ctx, path, undo):
    from docx import Document
    from lxml import etree
    doc = Document(path)
    pkg = doc.part.package
    qr_names = set()
    for part in pkg.iter_parts():
        pn = str(part.partname)
        if "/media/" not in pn:
            continue
        low = pn.lower()
        if not low.endswith((".png", ".jpg", ".jpeg", ".gif", ".bmp")):
            continue
        if _qr_decode(part.blob) is True:
            qr_names.add(pn)
    if not qr_names:
        return 0
    # 文档主部件里指向这些图片的 rel + 图形引用
    from docx.oxml.ns import qn
    doc_part = doc.part
    rid_map = {}
    for rid, rel in list(doc_part.rels.items()):
        target = rel.target_ref
        if any(target.endswith(os.path.basename(q)) for q in qr_names):
            rid_map[rid] = True
            del doc_part.rels[rid]
    # 移除引用了这些 rid 的 blip
    A_BLIP = qn("a:blip")
    R_EMBED = qn("r:embed")
    n = 0
    for el in doc.element.body.iter(A_BLIP):
        rid = el.get(R_EMBED)
        if rid in rid_map:
            pic = el.getparent()
            while pic is not None and pic.tag != qn("w:drawing"):
                pic = pic.getparent()
            if pic is not None:
                par = pic.getparent()
                if par is not None:
                    par.remove(pic)
                    n += 1
    ok = save_inplace(ctx, undo, path, doc.save)
    if ok and qr_names:
        # zip 手术：物理删除二维码图片部件
        tmp = path + ".__efe_qr__"
        keep = {pn.lstrip("/") for pn in qr_names}
        with zipfile.ZipFile(path) as zin, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
            for info in zin.infolist():
                if info.filename in keep:
                    continue
                zout.writestr(info, zin.read(info.filename))
        os.replace(tmp, path)
    return len(rid_map)


def _qr_xlsx(ctx, path, undo):
    from openpyxl import load_workbook
    wb = load_workbook(path)
    n = 0
    for ws in wb.worksheets:
        for img in list(getattr(ws, "_images", []) or []):
            try:
                blob = img._data()
            except Exception:
                continue
            if _qr_decode(blob) is True:
                ws._images.remove(img)
                n += 1
    if n:
        save_inplace(ctx, undo, path, wb.save)
    return n


def _qr_pptx(ctx, path, undo):
    from pptx import Presentation
    from pptx.enum.shapes import MSO_SHAPE_TYPE
    prs = Presentation(path)
    n = 0
    for slide in prs.slides:
        for shape in list(slide.shapes):
            try:
                if shape.shape_type != MSO_SHAPE_TYPE.PICTURE:
                    continue
                blob = shape.image.blob
            except Exception:
                continue
            if _qr_decode(blob) is True:
                shape._element.getparent().remove(shape._element)
                n += 1
    if n:
        save_inplace(ctx, undo, path, prs.save)
    return n


def _qr_pdf(ctx, path, undo):
    import features.content_pdf as cp
    if not cp.fitz:
        ctx.fail(path, "未安装 pymupdf")
        return 0
    fitz = cp.fitz
    try:
        from PIL import Image
        from pyzbar.pyzbar import decode as zdecode
    except ImportError:
        ctx.fail(path, "未安装 pyzbar")
        return 0
    doc = fitz.open(path)
    n = 0
    for page in doc:
        pix = page.get_pixmap(dpi=150)
        blob = pix.tobytes("png")
        dets = zdecode(Image.open(io.BytesIO(blob)))
        if not dets:
            continue
        scale = pix.width / page.rect.width
        for det in dets:
            r = det.rect
            page.add_redact_annot(fitz.Rect(r.x0 / scale, r.y0 / scale, r.x2 / scale, r.y2 / scale))
            n += 1
        page.apply_redactions(
            images=fitz.PDF_REDACT_IMAGE_REMOVE,
            graphics=fitz.PDF_REDACT_LINE_ART_NONE,
            text=fitz.PDF_REDACT_TEXT_NONE,
        )
    if n:
        save_inplace(ctx, undo, path, doc.save, doc.close)
    return n


def _run_remove_qrcode(ctx):
    undo = RunUndo(ctx, "删除二维码图片")
    changed = False
    for path in ctx.paths:
        ctx.check_cancel()
        ext = os.path.splitext(path)[1].lower()
        if not os.path.isfile(path):
            continue
        try:
            if ext == ".docx":
                n = _qr_docx(ctx, path, undo)
            elif ext == ".xlsx":
                n = _qr_xlsx(ctx, path, undo)
            elif ext == ".pptx":
                n = _qr_pptx(ctx, path, undo)
            elif ext == ".pdf":
                n = _qr_pdf(ctx, path, undo)
            else:
                ctx.skip(path, "仅支持 Word/Excel/PPT/PDF")
                continue
        except Exception as e:
            ctx.fail(path, "二维码检测失败: %s" % e)
            continue
        if n:
            changed = True
            ctx.ok(path, "删除 %d 张二维码" % n)
    undo.finalize(changed=changed)


register(Feature(
    id="remove_qrcode",
    name="删除二维码图片",
    category=CATEGORY,
    desc="批量删除 Word、Excel、PPT 和 PDF 文件中的带有二维码的图片。",
    input_mode=MODE_FILES,
    accepted_exts=DOCX_EXTS + XLSX_EXTS + PPTX_EXTS + PDF_EXTS,
    run=_run_remove_qrcode,
))


# ════════ 5. 按规则查找并替换文件内容（跨格式） ════════

def _modify_text_file(ctx, path, find, replace, use_regex):
    with open(path, "rb") as f:
        raw = f.read()
    text = raw.decode("utf-8", errors="replace")
    out = _apply_rules_to_text(text, find, replace, use_regex)
    if out is None:
        ctx.fail(path, "正则表达式无效")
        return
    undo = RunUndo(ctx, "查找替换文件内容")
    with open(path, "w", encoding="utf-8", newline="") as f:
        f.write(out)
    undo.finalize(changed=True)


def _modify_docx(ctx, path, find, replace, use_regex):
    from core.rules import ReplaceRule, MODE_REGEX, MODE_EXACT
    from features.content_word import word_replace
    rule = ReplaceRule(find=find, replace=replace,
                       mode=MODE_REGEX if use_regex else MODE_EXACT,
                       use_regex_in_replace=use_regex)
    ok, detail = word_replace(ctx, path, rule, {})
    if not ok:
        # 无匹配不算失败：原文件不动
        return 0
    return 1


def _modify_xlsx(ctx, path, find, replace, use_regex):
    from openpyxl import load_workbook
    wb = load_workbook(path)
    undo = RunUndo(ctx, "查找替换文件内容")
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for cell in row:
                if isinstance(cell.value, str) and (find in cell.value or (use_regex and re.search(find, cell.value))):
                    new = _apply_rules_to_text(cell.value, find, replace, use_regex)
                    if new is not None:
                        cell.value = new
    save_inplace(ctx, undo, path, wb.save)
    undo.finalize(changed=True)


def _modify_pptx(ctx, path, find, replace, use_regex):
    from pptx import Presentation
    prs = Presentation(path)
    undo = RunUndo(ctx, "查找替换文件内容")
    for slide in prs.slides:
        for shape in slide.shapes:
            if not shape.has_text_frame:
                continue
            for para in shape.text_frame.paragraphs:
                for run in para.runs:
                    new = _apply_rules_to_text(run.text, find, replace, use_regex)
                    if new is not None and new != run.text:
                        run.text = new
    save_inplace(ctx, undo, path, prs.save)
    undo.finalize(changed=True)


def _modify_pdf(ctx, path, find, replace, use_regex):
    import features.content_pdf as cp
    if not cp.fitz:
        ctx.fail(path, "未安装 pymupdf")
        return
    fitz = cp.fitz
    doc = fitz.open(path)
    undo = RunUndo(ctx, "查找替换文件内容")
    n = 0
    for page in doc:
        if use_regex:
            try:
                pat = re.compile(find)
            except re.error:
                ctx.fail(path, "正则表达式无效")
                return
            hits = []
            for m in re.finditer(find, page.get_text()):
                hits.append(m.group(0))
            # 用文本定位坐标做 redact + 重插
            for h in set(hits):
                for r in page.search_for(h):
                    page.add_redact_annot(r, text=replace, fontname="helv" if not any("\u4e00" <= c <= "\u9fff" for c in replace) else "cjk")
                    n += 1
        else:
            for r in page.search_for(find):
                page.add_redact_annot(r, text=replace, fontname="helv" if not any("\u4e00" <= c <= "\u9fff" for c in replace) else "cjk")
                n += 1
        page.apply_redactions(
            images=fitz.PDF_REDACT_IMAGE_NONE,
            graphics=fitz.PDF_REDACT_LINE_ART_NONE,
            text=fitz.PDF_REDACT_TEXT_REMOVE,
        )
    save_inplace(ctx, undo, path, doc.save, doc.close)
    undo.finalize(changed=True)


def _run_modify_file_content(ctx):
    find = str(ctx.params.get("find", "") or "")
    replace = str(ctx.params.get("replace", "") or "")
    use_regex = bool(ctx.params.get("regex", False))
    if not find:
        for path in ctx.paths:
            ctx.fail(path, "需要指定查找内容")
        return
    for path in ctx.paths:
        ctx.check_cancel()
        ext = os.path.splitext(path)[1].lower()
        if not os.path.isfile(path):
            continue
        try:
            if ext in TEXT_EXTS:
                _modify_text_file(ctx, path, find, replace, use_regex)
            elif ext == ".docx":
                _modify_docx(ctx, path, find, replace, use_regex)
            elif ext == ".xlsx":
                _modify_xlsx(ctx, path, find, replace, use_regex)
            elif ext == ".pptx":
                _modify_pptx(ctx, path, find, replace, use_regex)
            elif ext == ".pdf":
                _modify_pdf(ctx, path, find, replace, use_regex)
            else:
                ctx.skip(path, "不支持的文件类型")
                continue
        except Exception as e:
            ctx.fail(path, "替换失败: %s" % e)
            continue
        ctx.ok(path, "查找替换完成")


register(Feature(
    id="modify_file_content",
    name="按规则查找并替换文件内容",
    category=CATEGORY,
    desc="批量在文件中查找并替换相关内容，支持 Word、Excel、PPT、PDF、文本文件；支持精确或正则查找。",
    input_mode=MODE_FILES,
    accepted_exts=ALL_EXTS,
    params=[
        Param("find", "查找内容", PARAM_TEXT, ""),
        Param("replace", "替换为", PARAM_TEXT, ""),
        Param("regex", "正则表达式模式", PARAM_BOOL, False),
    ],
    run=_run_modify_file_content,
))


# ════════ 6. 导入 Excel 查找并替换文件内容 ════════

def _run_modify_content_from_excel(ctx):
    from openpyxl import load_workbook
    src = str(ctx.params.get("excel", "") or "")
    if not src or not os.path.isfile(src):
        for path in ctx.paths:
            ctx.fail(path, "需要提供 Excel 规则文件")
        return
    wb = load_workbook(src, data_only=True)
    ws = wb.active
    rows = list(ws.iter_rows(values_only=True))
    rules = []
    for i, row in enumerate(rows):
        if i == 0 and row and any(str(c or "").lower() in ("查找", "替换", "find", "replace", "正则", "regex", "文件") for c in row if c):
            continue  # 表头
        if not row or all(c is None for c in row):
            continue
        cells = [str(c) if c is not None else "" for c in row]
        find, replace, use_regex = cells[0], (cells[1] if len(cells) > 1 else ""), False
        if len(cells) > 2 and str(cells[2]).lower() in ("true", "1", "yes", "是"):
            use_regex = True
        rules.append((find, replace, use_regex))
    if not rules:
        for path in ctx.paths:
            ctx.fail(path, "Excel 中没有可用规则")
        return
    for path in ctx.paths:
        ctx.check_cancel()
        ext = os.path.splitext(path)[1].lower()
        if not os.path.isfile(path):
            continue
        ok_any = False
        for find, replace, use_regex in rules:
            if not find:
                continue
            if ext in TEXT_EXTS:
                _modify_text_file(ctx, path, find, replace, use_regex)
            elif ext == ".docx":
                _modify_docx(ctx, path, find, replace, use_regex)
            elif ext == ".xlsx":
                _modify_xlsx(ctx, path, find, replace, use_regex)
            elif ext == ".pptx":
                _modify_pptx(ctx, path, find, replace, use_regex)
            elif ext == ".pdf":
                _modify_pdf(ctx, path, find, replace, use_regex)
            else:
                ctx.skip(path, "不支持的文件类型")
                break
            ok_any = True
        if ok_any:
            ctx.ok(path, "应用 %d 条规则" % len(rules))


register(Feature(
    id="modify_content_from_excel",
    name="导入 Excel 查找并替换文件内容",
    category=CATEGORY,
    desc="根据导入的 Excel 中的查找替换规则来批量修改文件内容，支持 Word、Excel、PPT、PDF、文本文件。",
    input_mode=MODE_FILES,
    accepted_exts=ALL_EXTS,
    params=[Param("excel", "规则 Excel 文件", PARAM_FILE, "")],
    run=_run_modify_content_from_excel,
))
