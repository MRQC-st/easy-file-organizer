"""B3「文件属性」族 —— 7 个功能。

- clear_image_metadata：Pillow 重存图片，剥离 EXIF/文本块（不传 exif/icc 即不写入）。
- clear_office_pdf_metadata：docx/xlsx/pptx core-properties 全清 + docProps/app.xml
  Company/Manager 置空 + PDF DocInfo/XMP 删除（pikepdf）。
- change_office_pdf_metadata：同字段可写（标题/作者/主题/关键词/备注/最后修改者/公司）。
- word_protect：打开密码（msoffcrypto ECMA-376 Agile 加解密）+ 编辑限制
  （settings.xml w:documentProtection，enforcement 不带密码哈希）。
- excel_protect：openpyxl sheet/workbook protection + 打开密码（msoffcrypto）。
- ppt_protect：modifyVerifier 写保护哈希（SHA-512 + salt + spinCount）+ 打开密码。
- pdf_protect：pikepdf 加密（用户/所有者密码 + 权限位）与解密。

受限项（PR 覆盖表同步说明）：
- Word 编辑限制无密码哈希：Word 中可一键「停止保护」；带密码锁定需要
  cryptProviderType/cryptAlgorithmicSid 体系，python-docx 层面未实现。
- msoffcrypto 仅处理 OOXML（.docx/.xlsx/.pptx）；二进制 .doc/.xls/.ppt 不在本批范围。
"""

import base64
import hashlib
import os
import random
import re
import struct
import zipfile

from features.registry import (
    Feature, Param, register,
    MODE_FILES,
    PARAM_TEXT, PARAM_BOOL, PARAM_CHOICE,
)
from features.content_common import RunUndo, save_inplace

CATEGORY = "文件属性"

DOCX_EXTS = [".docx"]
XLSX_EXTS = [".xlsx"]
PPTX_EXTS = [".pptx"]
PDF_EXTS = [".pdf"]
OOXML_EXTS = DOCX_EXTS + XLSX_EXTS + PPTX_EXTS
IMG_EXTS = [".jpg", ".jpeg", ".png", ".tif", ".tiff", ".bmp", ".webp"]

EDIT_CHOICES = [
    ("readOnly", "只读"),
    ("comments", "仅批注"),
    ("trackedChanges", "仅修订"),
    ("forms", "仅填写窗体"),
]


# ════════ OOXML 打开密码（msoffcrypto ECMA-376 Agile） ════════

def _ooxml_encrypt(path, password, out_path):
    from msoffcrypto.format.ooxml import OOXMLFile
    with open(path, "rb") as fin:
        with open(out_path, "wb") as fout:
            OOXMLFile(fin).encrypt(password, fout)


def _ooxml_decrypt(path, password, out_path):
    from msoffcrypto import OfficeFile
    with open(path, "rb") as fin:
        f = OfficeFile(fin)
        f.load_key(password=password)
        with open(out_path, "wb") as fout:
            f.decrypt(fout)


def _protect_open_password(ctx, path, password, undo):
    try:
        _ooxml_encrypt(path, password, path + ".__efe_enc_tmp__")
    except Exception as e:
        ctx.fail(path, "加密失败: %s" % e)
        return False
    try:
        undo.backup(path)
        os.replace(path + ".__efe_enc_tmp__", path)
        return True
    except Exception as e:
        try:
            os.remove(path + ".__efe_enc_tmp__")
        except OSError:
            pass
        ctx.fail(path, "写入失败: %s" % e)
        return False


def _protect_remove_open_password(ctx, path, password):
    try:
        _ooxml_decrypt(path, password, path + ".__efe_dec_tmp__")
    except Exception as e:
        ctx.fail(path, "解密失败（密码错误或文件未加密？）: %s" % e)
        return False
    try:
        os.replace(path + ".__efe_dec_tmp__", path)
        return True
    except Exception as e:
        try:
            os.remove(path + ".__efe_dec_tmp__")
        except OSError:
            pass
        ctx.fail(path, "写入失败: %s" % e)
        return False


# ════════ OOXML 密码哈希（modifyVerifier 等） ════════

def _ooxml_password_hash(password, salt, spin_count=100000):
    """MS-OFFCRYPTO 口令哈希：H(salt+UTF16LE(pw))，再迭代 H(h+LE32(i))。"""
    h = hashlib.sha512(salt + password.encode("utf-16-le")).digest()
    for i in range(spin_count):
        h = hashlib.sha512(h + struct.pack("<I", i)).digest()
    return base64.b64encode(h).decode("ascii")


# ════════ docProps/app.xml 手术（Company/Manager） ════════

def _edit_app_xml(path, company=None, manager=None):
    """改写 docProps/app.xml 的 <Company>/<Manager> 文本；None = 不动该字段。"""
    if company is None and manager is None:
        return
    tmp = path + ".__efe_app_tmp__"
    with zipfile.ZipFile(path) as zin, \
            zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
        found = False
        for info in zin.infolist():
            data = zin.read(info.filename)
            if info.filename == "docProps/app.xml":
                found = True
                text = data.decode("utf-8", errors="replace")
                for tag, val in (("Company", company), ("Manager", manager)):
                    if val is None:
                        continue
                    if re.search(r"<%s[ >]" % tag, text):
                        text = re.sub(r"<%s>.*?</%s>" % (tag, tag),
                                      "<%s>%s</%s>" % (tag, val, tag),
                                      text, flags=re.DOTALL)
                        text = re.sub(r"<%s\s*/>" % tag,
                                      "<%s>%s</%s>" % (tag, val, tag),
                                      text, flags=re.DOTALL)
                    elif "</Properties>" in text:
                        text = text.replace(
                            "</Properties>",
                            "<%s>%s</%s></Properties>" % (tag, val, tag))
                data = text.encode("utf-8")
            zout.writestr(info, data)
    if not found:
        os.remove(tmp)
        return
    os.replace(tmp, path)


# ════════ Office core-properties 公共件 ════════

# 可置空的字符串属性（docx/pptx 的 setter 会把 None 变成字面量 "None"，必须用 ""；
# created/modified/last_printed 是 datetime、revision 是 int，库层面不支持置空，跳过）
_CORE_CLEAR_FIELDS = (
    "author", "creator", "category", "comments", "content_status",
    "identifier", "keywords", "language", "last_modified_by",
    "lastModifiedBy", "subject", "title", "version",
)


def _clear_core_props(props):
    for name in _CORE_CLEAR_FIELDS:
        if not hasattr(props, name):
            continue
        try:
            setattr(props, name, "")
        except Exception:
            pass


_CHANGE_FIELD_MAP = {  # 参数 key -> (docx/pptx 属性名, openpyxl 属性名)
    "title": ("title", "title"),
    "author": ("author", "creator"),
    "subject": ("subject", "subject"),
    "keywords": ("keywords", "keywords"),
    "comments": ("comments", "description"),
    "last_modified_by": ("last_modified_by", "lastModifiedBy"),
}


def _apply_core_props(props, params, openpyxl_style=False):
    changed = 0
    for key, (attr, xl_attr) in _CHANGE_FIELD_MAP.items():
        v = str(params.get(key, "") or "")
        if v.strip():
            setattr(props, xl_attr if openpyxl_style else attr, v)
            changed += 1
    return changed


def _clear_office(ctx, path, undo):
    ext = os.path.splitext(path)[1].lower()
    blank = lambda tmp, c="", m="": _edit_app_xml(tmp, company="", manager="")
    if ext == ".docx":
        from docx import Document
        doc = Document(path)
        _clear_core_props(doc.core_properties)
        return save_inplace(ctx, undo, path,
                            lambda out: (doc.save(out), blank(out)))
    if ext == ".xlsx":
        from openpyxl import load_workbook
        wb = load_workbook(path)
        _clear_core_props(wb.properties)
        return save_inplace(ctx, undo, path,
                            lambda out: (wb.save(out), blank(out)))
    if ext == ".pptx":
        from pptx import Presentation
        prs = Presentation(path)
        _clear_core_props(prs.core_properties)
        return save_inplace(ctx, undo, path,
                            lambda out: (prs.save(out), blank(out)))
    if ext == ".pdf":
        import pikepdf
        doc = pikepdf.open(path)
        try:
            try:
                info = doc.docinfo
                for k in list(info.keys()):
                    del info[k]
            except Exception:
                pass
            if "/Metadata" in doc.Root:
                del doc.Root.Metadata
        except Exception:
            pass
        return save_inplace(ctx, undo, path, doc.save, doc.close)
    return False


def _change_office(ctx, path, params, undo):
    ext = os.path.splitext(path)[1].lower()
    company = str(params.get("company", "") or "")
    company = company if company.strip() else None

    def set_app(tmp):
        if company is not None:
            _edit_app_xml(tmp, company=company)

    if ext == ".docx":
        from docx import Document
        doc = Document(path)
        n = _apply_core_props(doc.core_properties, params)
        return save_inplace(ctx, undo, path,
                            lambda out: (doc.save(out), set_app(out))), n
    if ext == ".xlsx":
        from openpyxl import load_workbook
        wb = load_workbook(path)
        n = _apply_core_props(wb.properties, params, openpyxl_style=True)
        return save_inplace(ctx, undo, path,
                            lambda out: (wb.save(out), set_app(out))), n
    if ext == ".pptx":
        from pptx import Presentation
        prs = Presentation(path)
        n = _apply_core_props(prs.core_properties, params)
        return save_inplace(ctx, undo, path,
                            lambda out: (prs.save(out), set_app(out))), n
    if ext == ".pdf":
        import pikepdf
        pdf_map = {"title": "/Title", "author": "/Author", "subject": "/Subject",
                   "keywords": "/Keywords", "comments": "/Comments"}
        doc = pikepdf.open(path)
        n = 0
        try:
            info = doc.docinfo
            for key, name in pdf_map.items():
                v = str(params.get(key, "") or "")
                if v.strip():
                    info[name] = v
                    n += 1
        finally:
            pass
        ok = save_inplace(ctx, undo, path, doc.save, doc.close)
        return ok, n
    return False, 0


def _run_clear_office_pdf_metadata(ctx):
    undo = RunUndo(ctx, "清空 Office 和 PDF 的元数据")
    changed = False
    for path in ctx.paths:
        ctx.check_cancel()
        ext = os.path.splitext(path)[1].lower()
        if not os.path.isfile(path):
            continue
        if ext not in OOXML_EXTS + PDF_EXTS:
            ctx.skip(path, "仅支持 Word/Excel/PPT/PDF")
            continue
        try:
            ok = _clear_office(ctx, path, undo)
        except Exception as e:
            ctx.fail(path, "清空失败: %s" % e)
            continue
        if ok:
            changed = True
            ctx.ok(path, "元数据已清空")
    undo.finalize(changed=changed)


register(Feature(
    id="clear_office_pdf_metadata",
    name="清空 Office 和 PDF 的元数据",
    category=CATEGORY,
    desc="批量清空 Word、Excel、PPT（含 docProps/app.xml 的公司/经理）和 PDF 的内置属性（作者、标题、公司等）。",
    input_mode=MODE_FILES,
    accepted_exts=OOXML_EXTS + PDF_EXTS,
    run=_run_clear_office_pdf_metadata,
))


_META_PARAMS = [
    Param("title", "标题", PARAM_TEXT, ""),
    Param("author", "作者", PARAM_TEXT, ""),
    Param("company", "公司", PARAM_TEXT, ""),
    Param("subject", "主题", PARAM_TEXT, ""),
    Param("keywords", "关键词", PARAM_TEXT, ""),
    Param("comments", "备注", PARAM_TEXT, ""),
    Param("last_modified_by", "最后修改者", PARAM_TEXT, ""),
]


def _run_change_office_pdf_metadata(ctx):
    undo = RunUndo(ctx, "修改 Office 和 PDF 的元数据")
    changed = False
    params = ctx.params
    for path in ctx.paths:
        ctx.check_cancel()
        ext = os.path.splitext(path)[1].lower()
        if not os.path.isfile(path):
            continue
        if ext not in OOXML_EXTS + PDF_EXTS:
            ctx.skip(path, "仅支持 Word/Excel/PPT/PDF")
            continue
        try:
            ok, n = _change_office(ctx, path, params, undo)
        except Exception as e:
            ctx.fail(path, "修改失败: %s" % e)
            continue
        if ok:
            changed = True
            ctx.ok(path, "已修改 %d 个字段" % n)
        else:
            ctx.fail(path, "写入失败")
    undo.finalize(changed=changed)


register(Feature(
    id="change_office_pdf_metadata",
    name="修改 Office 和 PDF 的元数据",
    category=CATEGORY,
    desc="批量修改 Word、Excel、PPT 和 PDF 的内置属性（标题、作者、公司、主题、关键词等），留空字段不修改。",
    input_mode=MODE_FILES,
    accepted_exts=OOXML_EXTS + PDF_EXTS,
    params=_META_PARAMS,
    run=_run_change_office_pdf_metadata,
))


# ════════ 1. 清空图片的元数据 ════════

def _run_clear_image_metadata(ctx):
    from PIL import Image
    undo = RunUndo(ctx, "清空图片的元数据")
    changed = False
    for path in ctx.paths:
        ctx.check_cancel()
        if os.path.splitext(path)[1].lower() not in IMG_EXTS or not os.path.isfile(path):
            ctx.skip(path, "仅支持常见图片格式")
            continue
        try:
            img = Image.open(path)
            fmt = img.format or "PNG"
            # 重存不带 exif/icc/pnginfo → EXIF 与文本块全部剥离
            ok = save_inplace(
                ctx, undo, path,
                lambda out, im=img, f=fmt: _resave(im, f, out))
        except Exception as e:
            ctx.fail(path, "清空失败: %s" % e)
            continue
        if ok:
            changed = True
            ctx.ok(path, "EXIF/元数据已清空")
    undo.finalize(changed=changed)


def _resave(img, fmt, out):
    if fmt == "JPEG":
        img.convert("RGB").save(out, "JPEG", quality=95)
    else:
        img.save(out, fmt)


register(Feature(
    id="clear_image_metadata",
    name="清空图片的元数据",
    category=CATEGORY,
    desc="批量删除图片中的 EXIF 等隐私元数据（相机参数、GPS 位置等），用 Pillow 重新保存剥离。",
    input_mode=MODE_FILES,
    accepted_exts=IMG_EXTS,
    run=_run_clear_image_metadata,
))


# ════════ 4. 添加或删除 Word 保护 ════════

def _run_word_protect(ctx):
    undo = RunUndo(ctx, "添加或删除 Word 保护")
    changed = False
    mode = str(ctx.params.get("mode", "add_open_password") or "add_open_password")
    password = str(ctx.params.get("password", "") or "")
    restrict = str(ctx.params.get("restrict_type", "readOnly") or "readOnly")
    for path in ctx.paths:
        ctx.check_cancel()
        if os.path.splitext(path)[1].lower() != ".docx" or not os.path.isfile(path):
            ctx.skip(path, "仅支持 .docx（打开密码走 OOXML 加密）")
            continue
        try:
            if mode == "add_open_password":
                if not password:
                    ctx.fail(path, "请填写打开密码")
                    continue
                ok = _protect_open_password(ctx, path, password, undo)
                detail = "已设置打开密码"
            elif mode == "remove_open_password":
                ok = _protect_remove_open_password(ctx, path, password)
                detail = "已解除打开密码"
            elif mode == "add_edit_restriction":
                ok = _word_edit_restrict(ctx, path, restrict, undo)
                detail = "已设置编辑限制（%s）" % restrict
            elif mode == "remove_edit_restriction":
                ok = _word_edit_unrestrict(ctx, path, undo)
                detail = "已解除编辑限制"
            else:
                ctx.fail(path, "未知操作")
                continue
        except Exception as e:
            ctx.fail(path, "失败: %s" % e)
            continue
        if ok:
            changed = True
            ctx.ok(path, detail)
    undo.finalize(changed=changed)


def _word_edit_restrict(ctx, path, restrict, undo):
    from docx import Document
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    doc = Document(path)
    settings = doc.settings.element
    old = settings.find(qn("w:documentProtection"))
    if old is not None:
        settings.remove(old)
    el = OxmlElement("w:documentProtection")
    el.set(qn("w:edit"), restrict)
    el.set(qn("w:enforcement"), "1")
    settings.append(el)
    return save_inplace(ctx, undo, path, doc.save)


def _word_edit_unrestrict(ctx, path, undo):
    from docx import Document
    from docx.oxml.ns import qn
    doc = Document(path)
    settings = doc.settings.element
    old = settings.find(qn("w:documentProtection"))
    if old is None:
        ctx.fail(path, "未设置编辑限制")
        return False
    settings.remove(old)
    return save_inplace(ctx, undo, path, doc.save)


register(Feature(
    id="word_protect",
    name="添加或删除 Word 保护",
    category=CATEGORY,
    desc="批量设置或删除 Word 的保护：打开密码（ECMA-376 Agile 加密）、编辑限制（只读/批注/修订/窗体）。",
    input_mode=MODE_FILES,
    accepted_exts=DOCX_EXTS,
    params=[
        Param("mode", "操作", PARAM_CHOICE, "add_open_password", options=[
            ("add_open_password", "添加打开密码"),
            ("remove_open_password", "删除打开密码"),
            ("add_edit_restriction", "添加编辑限制"),
            ("remove_edit_restriction", "删除编辑限制"),
        ]),
        Param("password", "密码（删除打开密码时填写原密码）", PARAM_TEXT, ""),
        Param("restrict_type", "编辑限制类型", PARAM_CHOICE, "readOnly", options=EDIT_CHOICES),
    ],
    run=_run_word_protect,
))


# ════════ 5. 添加或删除 Excel 保护 ════════

def _run_excel_protect(ctx):
    undo = RunUndo(ctx, "添加或删除 Excel 保护")
    changed = False
    mode = str(ctx.params.get("mode", "add_open_password") or "add_open_password")
    password = str(ctx.params.get("password", "") or "")
    for path in ctx.paths:
        ctx.check_cancel()
        if os.path.splitext(path)[1].lower() != ".xlsx" or not os.path.isfile(path):
            ctx.skip(path, "仅支持 .xlsx")
            continue
        try:
            if mode in ("add_open_password", "remove_open_password"):
                if mode == "add_open_password":
                    if not password:
                        ctx.fail(path, "请填写打开密码")
                        continue
                    ok = _protect_open_password(ctx, path, password, undo)
                    detail = "已设置打开密码"
                else:
                    ok = _protect_remove_open_password(ctx, path, password)
                    detail = "已解除打开密码"
            else:
                from openpyxl import load_workbook
                from openpyxl.workbook.protection import WorkbookProtection
                from openpyxl.worksheet.protection import SheetProtection
                wb = load_workbook(path)
                if mode == "add_sheet_protection":
                    for ws in wb.worksheets:
                        if password:
                            ws.protection.set_password(password)
                        else:
                            ws.protection = SheetProtection(sheet=True)
                    detail = "已开启全部工作表编辑保护"
                elif mode == "remove_sheet_protection":
                    for ws in wb.worksheets:
                        ws.protection = SheetProtection()
                    detail = "已解除全部工作表编辑保护"
                elif mode == "add_workbook_protection":
                    sec = WorkbookProtection(lockStructure=True)
                    if password:
                        sec.workbookPassword = password
                    wb.security = sec
                    detail = "已开启工作簿结构保护"
                elif mode == "remove_workbook_protection":
                    wb.security = None
                    detail = "已解除工作簿结构保护"
                else:
                    ctx.fail(path, "未知操作")
                    continue
                ok = save_inplace(ctx, undo, path, wb.save)
        except Exception as e:
            ctx.fail(path, "失败: %s" % e)
            continue
        if ok:
            changed = True
            ctx.ok(path, detail)
    undo.finalize(changed=changed)


register(Feature(
    id="excel_protect",
    name="添加或删除 Excel 保护",
    category=CATEGORY,
    desc="批量设置或删除 Excel 的保护：打开密码（ECMA-376 Agile 加密）、工作表编辑保护、工作簿结构保护。",
    input_mode=MODE_FILES,
    accepted_exts=XLSX_EXTS,
    params=[
        Param("mode", "操作", PARAM_CHOICE, "add_open_password", options=[
            ("add_open_password", "添加打开密码"),
            ("remove_open_password", "删除打开密码"),
            ("add_sheet_protection", "开启工作表编辑保护"),
            ("remove_sheet_protection", "解除工作表编辑保护"),
            ("add_workbook_protection", "开启工作簿结构保护"),
            ("remove_workbook_protection", "解除工作簿结构保护"),
        ]),
        Param("password", "密码（删除/设置保护均可用）", PARAM_TEXT, ""),
    ],
    run=_run_excel_protect,
))


# ════════ 6. 添加或删除 PPT 保护 ════════

def _ppt_modify_verifier(prs, password, undo, ctx, path):
    """写入 p:modifyVerifier（SHA-512 + salt + spinCount）实现「修改密码」写保护。"""
    from pptx.oxml.ns import qn
    from lxml import etree
    root = prs._element
    old = root.find(qn("p:modifyVerifier"))
    if old is not None:
        root.remove(old)
    salt = bytes(random.getrandbits(8) for _ in range(16))
    el = etree.SubElement(root, qn("p:modifyVerifier"))
    el.set("algorithmName", "SHA-512")
    el.set("hashValue", _ooxml_password_hash(password, salt))
    el.set("saltValue", base64.b64encode(salt).decode("ascii"))
    el.set("spinCount", "100000")
    return save_inplace(ctx, undo, path, prs.save)


def _ppt_remove_modify_verifier(ctx, path, undo):
    from pptx import Presentation
    from pptx.oxml.ns import qn
    prs = Presentation(path)
    root = prs._element
    old = root.find(qn("p:modifyVerifier"))
    if old is None:
        ctx.fail(path, "未设置修改密码保护")
        return False
    root.remove(old)
    return save_inplace(ctx, undo, path, prs.save)


def _run_ppt_protect(ctx):
    undo = RunUndo(ctx, "添加或删除 PPT 保护")
    changed = False
    mode = str(ctx.params.get("mode", "add_open_password") or "add_open_password")
    password = str(ctx.params.get("password", "") or "")
    for path in ctx.paths:
        ctx.check_cancel()
        if os.path.splitext(path)[1].lower() != ".pptx" or not os.path.isfile(path):
            ctx.skip(path, "仅支持 .pptx")
            continue
        try:
            if mode == "add_open_password":
                if not password:
                    ctx.fail(path, "请填写打开密码")
                    continue
                ok = _protect_open_password(ctx, path, password, undo)
                detail = "已设置打开密码"
            elif mode == "remove_open_password":
                ok = _protect_remove_open_password(ctx, path, password)
                detail = "已解除打开密码"
            elif mode == "add_edit_restriction":
                from pptx import Presentation
                prs = Presentation(path)
                ok = _ppt_modify_verifier(prs, password or " ", undo, ctx, path)
                detail = "已设置修改密码保护"
            elif mode == "remove_edit_restriction":
                ok = _ppt_remove_modify_verifier(ctx, path, undo)
                detail = "已解除修改密码保护"
            else:
                ctx.fail(path, "未知操作")
                continue
        except Exception as e:
            ctx.fail(path, "失败: %s" % e)
            continue
        if ok:
            changed = True
            ctx.ok(path, detail)
    undo.finalize(changed=changed)


register(Feature(
    id="ppt_protect",
    name="添加或删除 PPT 保护",
    category=CATEGORY,
    desc="批量设置或删除 PPT 的保护：打开密码（ECMA-376 Agile 加密）、修改密码（presentation.xml modifyVerifier）。",
    input_mode=MODE_FILES,
    accepted_exts=PPTX_EXTS,
    params=[
        Param("mode", "操作", PARAM_CHOICE, "add_open_password", options=[
            ("add_open_password", "添加打开密码"),
            ("remove_open_password", "删除打开密码"),
            ("add_edit_restriction", "添加修改密码"),
            ("remove_edit_restriction", "删除修改密码"),
        ]),
        Param("password", "密码", PARAM_TEXT, ""),
    ],
    run=_run_ppt_protect,
))


# ════════ 7. 添加或删除 PDF 保护 ════════

def _run_pdf_protect(ctx):
    import pikepdf
    undo = RunUndo(ctx, "添加或删除 PDF 保护")
    changed = False
    mode = str(ctx.params.get("mode", "add") or "add")
    user_pw = str(ctx.params.get("user_password", "") or "")
    owner_pw = str(ctx.params.get("owner_password", "") or "")
    allow_printing = bool(ctx.params.get("allow_printing", True))
    allow_copy = bool(ctx.params.get("allow_copy", False))
    for path in ctx.paths:
        ctx.check_cancel()
        if os.path.splitext(path)[1].lower() != ".pdf" or not os.path.isfile(path):
            ctx.skip(path, "仅支持 PDF")
            continue
        try:
            if mode == "add":
                if not user_pw and not owner_pw:
                    ctx.fail(path, "请填写用户密码或所有者密码")
                    continue
                doc = pikepdf.open(path)
                perms = pikepdf.Permissions(
                    extract=allow_copy,
                    modify_annotation=False, modify_assembly=False,
                    modify_form=False, modify_other=False,
                    print_lowres=allow_printing, print_highres=allow_printing,
                )
                enc = pikepdf.Encryption(
                    user=user_pw, owner=owner_pw or user_pw,
                    R=6, allow=perms)
                ok = save_inplace(ctx, undo, path,
                                  lambda out, e=enc: doc.save(out, encryption=e),
                                  doc.close)
                detail = "已加密（用户密码=%s）" % ("已设" if user_pw else "无")
            elif mode == "remove":
                doc = pikepdf.open(path, password=user_pw or None)
                ok = save_inplace(ctx, undo, path, doc.save, doc.close)
                detail = "已解密/解除限制"
            else:
                ctx.fail(path, "未知操作")
                continue
        except pikepdf.PasswordError:
            ctx.fail(path, "密码错误")
            continue
        except Exception as e:
            ctx.fail(path, "失败: %s" % e)
            continue
        if ok:
            changed = True
            ctx.ok(path, detail)
    undo.finalize(changed=changed)


register(Feature(
    id="pdf_protect",
    name="添加或删除 PDF 保护",
    category=CATEGORY,
    desc="批量设置或删除 PDF 的保护：用户/所有者密码（AES-256）+ 权限位（打印/复制），或解密解除限制。",
    input_mode=MODE_FILES,
    accepted_exts=PDF_EXTS,
    params=[
        Param("mode", "操作", PARAM_CHOICE, "add", options=[
            ("add", "添加保护（加密）"),
            ("remove", "删除保护（解密）"),
        ]),
        Param("user_password", "用户密码（打开密码）", PARAM_TEXT, ""),
        Param("owner_password", "所有者密码（空=同用户密码）", PARAM_TEXT, ""),
        Param("allow_printing", "允许打印", PARAM_BOOL, True),
        Param("allow_copy", "允许复制内容", PARAM_BOOL, False),
    ],
    run=_run_pdf_protect,
))
