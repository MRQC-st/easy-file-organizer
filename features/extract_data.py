"""B3「数据提取」族 —— 5 个功能。

- extract_document_images：Word/Excel/PPT/PDF 中的图片导出到指定目录（命名=源文件名_序号）。
- extract_document_pages：Word/PPT/PDF 指定页导出为新文件（复用 B2 页级删除 handler 思路）。
- extract_ppt_remarks：PPT 备注汇总输出 TXT/CSV/Excel（core.export_rows）。
- extract_file_list：所选文件的路径/名称/扩展名/大小/修改时间清单 → Excel/TXT。
- extract_folder_list：文件夹递归清单（文件+子文件夹+统计）→ Excel/TXT。

提取类功能均为「纯生成」：不改源文件，产物登记进撤销账本（撤销=删除新建文件）。
"""

import os
import re
import shutil
import time

from features.registry import (
    Feature, Param, register,
    MODE_FILES, MODE_FOLDERS,
    PARAM_TEXT, PARAM_BOOL, PARAM_FOLDER,
    collect_files,
)
from features.content_common import RunUndo, parse_page_spec

CATEGORY = "数据提取"

DOCX_EXTS = [".docx"]
XLSX_EXTS = [".xlsx"]
PPTX_EXTS = [".pptx"]
PDF_EXTS = [".pdf"]
IMG_EXTS = DOCX_EXTS + XLSX_EXTS + PPTX_EXTS + PDF_EXTS

_FILE_HEADERS = ["路径", "文件名", "扩展名", "大小(KB)", "修改时间"]


def _file_row(path):
    """一行文件基本信息：路径 / 文件名 / 扩展名 / 大小(KB) / 修改时间。"""
    try:
        st = os.stat(path)
        size_kb = "%.1f" % (st.st_size / 1024.0)
        mtime = time.strftime("%Y-%m-%d %H:%M:%S", time.localtime(st.st_mtime))
    except OSError:
        size_kb, mtime = "?", "?"
    return (path, os.path.basename(path), os.path.splitext(path)[1].lower(),
            size_kb, mtime)


def _safe_stem(path):
    """源文件名（去扩展名），替换跨平台文件名非法字符。"""
    stem = os.path.splitext(os.path.basename(path))[0]
    return re.sub(r'[<>:"/\\|?*]', "_", stem) or "file"


# ════════ 1. 提取文档中的图片 ════════

def _images_docx(path):
    """docx 包内全部 media 图片部件（含页眉/页脚/未引用？只取 media 目录已引用的）。"""
    from docx import Document
    doc = Document(path)
    out = []
    for part in doc.part.package.iter_parts():
        pn = str(part.partname)
        if "/media/" not in pn:
            continue
        ext = os.path.splitext(pn)[1].lower()
        if ext not in (".png", ".jpg", ".jpeg", ".gif", ".bmp", ".tiff", ".webp"):
            continue
        out.append((ext, part.blob))
    return out


def _images_xlsx(path):
    from openpyxl import load_workbook
    wb = load_workbook(path)
    out = []
    for ws in wb.worksheets:
        for img in list(getattr(ws, "_images", []) or []):
            try:
                blob = img._data()
            except Exception:
                continue
            fmt = getattr(img, "format", None) or "png"
            ext = "." + str(fmt).lower().lstrip(".")
            if ext not in (".png", ".jpg", ".jpeg", ".gif", ".bmp"):
                ext = ".png"
            out.append((ext, blob))
    return out


def _images_pptx(path):
    from pptx import Presentation
    from pptx.enum.shapes import MSO_SHAPE_TYPE
    prs = Presentation(path)
    out = []
    for slide in prs.slides:
        for shape in slide.shapes:
            if shape.shape_type != MSO_SHAPE_TYPE.PICTURE:
                continue
            try:
                blob = shape.image.blob
                ext = "." + shape.image.ext
            except Exception:
                continue
            out.append((ext, blob))
    return out


def _images_pdf(path):
    import features.content_pdf as cp
    if not cp.fitz:
        raise RuntimeError("未安装 pymupdf")
    doc = cp.fitz.open(path)
    try:
        out = []
        for page in doc:
            for info in page.get_images(full=True):
                try:
                    extracted = doc.extract_image(info[0])
                except Exception:
                    continue
                out.append(("." + extracted["ext"], extracted["image"]))
        return out
    finally:
        doc.close()


def _run_extract_document_images(ctx):
    out_dir = str(ctx.params.get("out_dir", "") or "")
    if not out_dir or not os.path.isdir(out_dir):
        for path in ctx.paths:
            ctx.fail(path, "请选择有效的输出目录")
        return
    undo = RunUndo(ctx, "提取文档中的图片")
    for path in ctx.paths:
        ctx.check_cancel()
        ext = os.path.splitext(path)[1].lower()
        if not os.path.isfile(path):
            continue
        try:
            if ext == ".docx":
                imgs = _images_docx(path)
            elif ext == ".xlsx":
                imgs = _images_xlsx(path)
            elif ext == ".pptx":
                imgs = _images_pptx(path)
            elif ext == ".pdf":
                imgs = _images_pdf(path)
            else:
                ctx.skip(path, "仅支持 Word/Excel/PPT/PDF")
                continue
        except Exception as e:
            ctx.fail(path, "提取失败: %s" % e)
            continue
        if not imgs:
            ctx.fail(path, "未找到图片")
            continue
        stem = _safe_stem(path)
        for i, (img_ext, blob) in enumerate(imgs, 1):
            out_path = os.path.join(out_dir, "%s_%d%s" % (stem, i, img_ext))
            with open(out_path, "wb") as f:
                f.write(blob)
            undo.created(out_path)
        ctx.ok(path, "提取 %d 张图片" % len(imgs))
    undo.finalize(changed=True)


register(Feature(
    id="extract_document_images",
    name="提取文档中的图片",
    category=CATEGORY,
    desc="批量提取 Word、Excel、PPT 和 PDF 文档中的图片到指定目录（命名=源文件名_序号）。",
    input_mode=MODE_FILES,
    accepted_exts=IMG_EXTS,
    params=[Param("out_dir", "输出目录", PARAM_FOLDER, "")],
    run=_run_extract_document_images,
))


# ════════ 2. 提取 Word、PPT、PDF 的页 ════════

def _page_out_path(path, out_dir, pages_spec):
    base = "%s_页%s%s" % (_safe_stem(path), str(pages_spec).replace(" ", "") or "all",
                          os.path.splitext(path)[1].lower())
    candidate = os.path.join(out_dir, base)
    n = 1
    while os.path.exists(candidate):
        stem, ext = os.path.splitext(base)
        candidate = os.path.join(out_dir, "%s(%d)%s" % (stem, n, ext))
        n += 1
    return candidate


def _complement_spec(pages, total):
    """选中页码的补集 → "1,3-5" 规格。全选返回 ""（无需删页）。"""
    drop = [p for p in range(1, total + 1) if p not in set(pages)]
    if not drop:
        return ""
    parts = []
    i = 0
    while i < len(drop):
        j = i
        while j + 1 < len(drop) and drop[j + 1] == drop[j] + 1:
            j += 1
        parts.append(str(drop[i]) if i == j else "%d-%d" % (drop[i], drop[j]))
        i = j + 1
    return ",".join(parts)


def _run_extract_document_pages(ctx):
    out_dir = str(ctx.params.get("out_dir", "") or "")
    pages_spec = str(ctx.params.get("pages", "") or "")
    if not out_dir or not os.path.isdir(out_dir):
        for path in ctx.paths:
            ctx.fail(path, "请选择有效的输出目录")
        return
    if not pages_spec.strip():
        for path in ctx.paths:
            ctx.fail(path, "请填写页码（如 1,3,5-8 或 all）")
        return
    undo = RunUndo(ctx, "提取文档指定页")
    for path in ctx.paths:
        ctx.check_cancel()
        ext = os.path.splitext(path)[1].lower()
        if not os.path.isfile(path):
            continue
        try:
            if ext == ".docx":
                ok, detail = _extract_docx_pages(ctx, path, pages_spec, out_dir, undo)
            elif ext == ".pptx":
                ok, detail = _extract_pptx_pages(ctx, path, pages_spec, out_dir, undo)
            elif ext == ".pdf":
                ok, detail = _extract_pdf_pages(ctx, path, pages_spec, out_dir, undo)
            else:
                ctx.skip(path, "仅支持 Word/PPT/PDF")
                continue
        except Exception as e:
            ctx.fail(path, "提取失败: %s" % e)
            continue
        if ok:
            ctx.ok(path, detail)
        elif detail is not None:
            ctx.fail(path, detail)
    undo.finalize(changed=True)


def _extract_docx_pages(ctx, path, pages_spec, out_dir, undo):
    """复制原件 → 在副本上用 B2 word_page_replace 删除补集页。"""
    from docx import Document
    from features.content_word import word_page_replace
    total = len(Document(path).sections)
    pages, err = parse_page_spec(pages_spec, total, allow_all=True)
    if err:
        return False, err
    out_path = _page_out_path(path, out_dir, pages_spec)
    shutil.copy2(path, out_path)
    undo.created(out_path)
    complement = _complement_spec(pages, total)
    if complement:
        # 复用 B2 页级 handler：handler 内部用独立 RunUndo 备份副本（副本本身即新建文件，
        # 外层账本以 created 登记撤销=删除新文件）
        handler_undo = RunUndo(ctx, "提取文档指定页（副本删页）")
        ok, detail = word_page_replace(ctx, out_path, complement, "delete", "",
                                       handler_undo)
        if not ok:
            os.remove(out_path)
            undo._created.remove(out_path)
            if detail == "写入失败":
                return False, None  # save_inplace 已报错，避免重复计数
            return False, detail
    return True, "已提取 %d 页 → %s" % (len(pages), os.path.basename(out_path))


def _extract_pptx_pages(ctx, path, pages_spec, out_dir, undo):
    from pptx import Presentation
    from features.content_ppt import _drop_slides
    from features.content_common import parse_page_spec as _pps
    prs = Presentation(path)
    total = len(prs.slides)
    pages, err = parse_page_spec(pages_spec, total, allow_all=True)
    if err:
        return False, err
    out_path = _page_out_path(path, out_dir, pages_spec)
    shutil.copy2(path, out_path)
    undo.created(out_path)
    prs = Presentation(out_path)
    # _drop_slides 第二个参数是要删除的页索引（0-based）→ 传补集
    drop = [i for i in range(total) if (i + 1) not in set(pages)]
    _drop_slides(prs, drop)
    prs.save(out_path)
    return True, "已提取 %d 页 → %s" % (len(pages), os.path.basename(out_path))


def _extract_pdf_pages(ctx, path, pages_spec, out_dir, undo):
    import features.content_pdf as cp
    if not cp.fitz:
        return False, "未安装 pymupdf"
    from features.content_common import parse_page_spec as _pps
    doc = cp.fitz.open(path)
    try:
        total = doc.page_count
        pages, err = parse_page_spec(pages_spec, total, allow_all=True)
        if err:
            return False, err
        out_path = _page_out_path(path, out_dir, pages_spec)
        doc.select([p - 1 for p in pages])
        doc.save(out_path)
        undo.created(out_path)
        return True, "已提取 %d 页 → %s" % (len(pages), os.path.basename(out_path))
    finally:
        doc.close()


register(Feature(
    id="extract_document_pages",
    name="提取 Word、PPT、PDF 的页",
    category=CATEGORY,
    desc="批量提取 Word、PPT 和 PDF 文件中的指定页并保存为新文件（不动源文件）。",
    input_mode=MODE_FILES,
    accepted_exts=DOCX_EXTS + PPTX_EXTS + PDF_EXTS,
    params=[
        Param("pages", "页码（1-based，如 1,3,5-8 或 all）", PARAM_TEXT, ""),
        Param("out_dir", "输出目录", PARAM_FOLDER, ""),
    ],
    run=_run_extract_document_pages,
))


# ════════ 3. 提取 PPT 中的备注 ════════

def _run_extract_ppt_remarks(ctx):
    from core.export import export_rows
    out_file = str(ctx.params.get("out_file", "") or "").strip()
    rows = []
    n_ppt = 0
    for path in ctx.paths:
        ctx.check_cancel()
        if os.path.splitext(path)[1].lower() != ".pptx" or not os.path.isfile(path):
            ctx.skip(path, "仅支持 PPT 文件")
            continue
        try:
            from pptx import Presentation
            prs = Presentation(path)
        except Exception as e:
            ctx.fail(path, "读取失败: %s" % e)
            continue
        n_note = 0
        for i, slide in enumerate(prs.slides, 1):
            text = ""
            if slide.has_notes_slide:
                tf = slide.notes_slide.notes_text_frame
                text = tf.text.strip() if tf is not None else ""
            if text:
                rows.append((os.path.basename(path), i, text))
                n_note += 1
        n_ppt += 1
        ctx.ok(path, "提取 %d 条备注" % n_note)
    if not n_ppt:
        return
    if not out_file:
        first_dir = os.path.dirname(next(p for p in ctx.paths if os.path.isfile(p)))
        out_file = os.path.join(first_dir, "PPT备注汇总.txt")
    out_file = unique_out_file(out_file)
    try:
        export_rows(rows, out_file, headers=["文件", "页码", "备注"])
    except Exception as e:
        for path in ctx.paths:
            if os.path.splitext(path)[1].lower() == ".pptx":
                ctx.fail(path, "导出失败: %s" % e)
        return
    undo = RunUndo(ctx, "提取 PPT 备注")
    undo.created(out_file)
    undo.finalize(changed=True)


def unique_out_file(path):
    """输出文件已存在时加 (1)(2) 后缀，不覆盖旧清单。"""
    stem, ext = os.path.splitext(path)
    n = 1
    while os.path.exists(path):
        path = "%s(%d)%s" % (stem, n, ext)
        n += 1
    return path


register(Feature(
    id="extract_ppt_remarks",
    name="提取 PPT 中的备注",
    category=CATEGORY,
    desc="批量提取 PPT 文件中的备注信息并汇总输出到 TXT/CSV/Excel 文件。",
    input_mode=MODE_FILES,
    accepted_exts=PPTX_EXTS,
    params=[Param("out_file", "输出文件（.txt/.csv/.xlsx；空=首个 PPT 同目录）", PARAM_TEXT, "")],
    run=_run_extract_ppt_remarks,
))


# ════════ 4. 提取文件路径名称清单 ════════

def _run_extract_file_list(ctx):
    from core.export import export_rows
    out_file = str(ctx.params.get("out_file", "") or "").strip()
    rows = [_file_row(p) for p in ctx.paths if os.path.isfile(p)]
    if not rows:
        for p in ctx.paths:
            ctx.fail(p, "没有可用的文件")
        return
    if not out_file:
        out_file = os.path.join(
            os.path.dirname(ctx.paths[0]),
            "文件清单.xlsx")
    out_file = unique_out_file(out_file)
    try:
        export_rows(rows, out_file, headers=_FILE_HEADERS)
    except Exception as e:
        for p in ctx.paths:
            ctx.fail(p, "导出失败: %s" % e)
        return
    undo = RunUndo(ctx, "提取文件路径名称清单")
    undo.created(out_file)
    undo.finalize(changed=True)
    for p in ctx.paths:
        ctx.ok(p, "清单 → %s" % os.path.basename(out_file))


register(Feature(
    id="extract_file_list",
    name="提取文件路径名称清单",
    category=CATEGORY,
    desc="将所选文件的路径、名称、扩展名、大小、修改时间等基本信息汇总到一个 Excel 或 TXT 文件。",
    input_mode=MODE_FILES,
    params=[Param("out_file", "输出文件（.xlsx/.csv/.txt；空=首个文件同目录）", PARAM_TEXT, "")],
    run=_run_extract_file_list,
))


# ════════ 5. 提取文件夹路径名称清单 ════════

def _run_extract_folder_list(ctx):
    from core.export import export_rows
    from features.registry import collect_folders
    recursive = bool(ctx.params.get("recursive", False))
    out_file = str(ctx.params.get("out_file", "") or "").strip()
    rows = []
    n_file = 0
    n_dir = 0
    for folder in ctx.paths:
        if not os.path.isdir(folder):
            ctx.skip(folder, "不是文件夹")
            continue
        if recursive:
            for root, dirs, names in os.walk(folder):
                for d in sorted(dirs):
                    dp = os.path.join(root, d)
                    rows.append(("文件夹", dp, d, "", "", _file_row(dp)[4]))
                    n_dir += 1
                for n in sorted(names):
                    fp = os.path.join(root, n)
                    r = _file_row(fp)
                    rows.append(("文件",) + r)
                    n_file += 1
        else:
            for n in sorted(os.listdir(folder)):
                fp = os.path.join(folder, n)
                if os.path.isdir(fp):
                    rows.append(("文件夹", fp, n, "", "", _file_row(fp)[4]))
                    n_dir += 1
                else:
                    r = _file_row(fp)
                    rows.append(("文件",) + r)
                    n_file += 1
    if n_file + n_dir == 0:
        for p in ctx.paths:
            ctx.fail(p, "没有可统计的内容")
        return
    if not out_file:
        out_file = os.path.join(ctx.paths[0], "文件夹清单.xlsx")
    out_file = unique_out_file(out_file)
    try:
        export_rows(rows, out_file, headers=["类型"] + _FILE_HEADERS)
    except Exception as e:
        for p in ctx.paths:
            ctx.fail(p, "导出失败: %s" % e)
        return
    undo = RunUndo(ctx, "提取文件夹路径名称清单")
    undo.created(out_file)
    undo.finalize(changed=True)
    for p in ctx.paths:
        if os.path.isdir(p):
            ctx.ok(p, "文件 %d 个、子文件夹 %d 个 → %s"
                   % (n_file, n_dir, os.path.basename(out_file)))


register(Feature(
    id="extract_folder_list",
    name="提取文件夹路径名称清单",
    category=CATEGORY,
    desc="将文件夹中的所有文件和子文件夹的路径、名称、扩展名等信息汇总到一个 Excel 或 TXT 文件（含统计）。",
    input_mode=MODE_FOLDERS,
    params=[
        Param("recursive", "递归子文件夹", PARAM_BOOL, False),
        Param("out_file", "输出文件（.xlsx/.csv/.txt；空=首个文件夹内）", PARAM_TEXT, ""),
    ],
    run=_run_extract_folder_list,
))
