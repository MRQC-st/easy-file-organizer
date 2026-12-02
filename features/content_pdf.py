"""B2e PDF 族 —— 扁平化/页眉页脚/页链接/图片/链接/彩色/空白（8 个功能）。

依赖：pymupdf>=1.24（CI 固定 1.24.0，cp38~cp312 Windows 轮子齐全）。
分发 handler：pdf_page_replace / pdf_page_insert。
"""

import os

try:
    import pymupdf as fitz
except ImportError:  # 1.24.0 仅提供 fitz 包名
    try:
        import fitz
    except ImportError:  # pragma: no cover
        fitz = None

from features.registry import (
    Feature, Param, register,
    MODE_FILES,
    PARAM_TEXT, PARAM_INT, PARAM_BOOL, PARAM_CHOICE, PARAM_FILE,
)
from features.content_common import RunUndo, save_inplace

CATEGORY = "文件内容"
PDF_EXTS = [".pdf"]

_HF_BAND = 24.0  # 页眉页脚判定的页边距带（pt）


def _redact_kwargs():
    """红字参数：1.24.x 常量在 pymupdf.mupdf 子模块，新版本在顶层。"""
    m = getattr(fitz, "mupdf", None) or fitz
    return dict(
        images=m.PDF_REDACT_IMAGE_NONE,
        graphics=m.PDF_REDACT_LINE_ART_NONE,
        text=m.PDF_REDACT_TEXT_REMOVE,
    )


def _pdf_files(ctx):
    out = []
    for p in ctx.paths:
        if os.path.isfile(p):
            out.append(p)
        else:
            from features.registry import collect_files
            out.extend(collect_files([p], recursive=False))
    return out


def _require_fitz(ctx):
    global fitz
    if fitz is None:
        for path in ctx.paths:
            ctx.fail(path, "未安装 pymupdf（pip install pymupdf）")
        return False
    return True


def _sub_page_numbers(text, page_no, page_count):
    """&P = 当前页码，&N = 总页数。"""
    return str(text).replace("&P", str(page_no)).replace("&N", str(page_count))


def _insert_text(page, pos, text, size=10.0):
    """纯 ASCII 走 helv；含 CJK 走 TextWriter + 内置 CJK 字体。"""
    text = text.strip()
    if not text:
        return
    has_cjk = any("\u4e00" <= ch <= "\u9fff" for ch in text)
    if not has_cjk:
        page.insert_text(pos, text, fontsize=size, fontname="helv")
        return
    tw = fitz.TextWriter(page.rect)
    font = fitz.Font("cjk")
    tw.append(pos, text, font=font, fontsize=size)
    tw.write_text(page)


# ════════ 1. 扁平化 PDF ════════

def _run_pdf_flatten(ctx):
    if not _require_fitz(ctx):
        return
    undo = RunUndo(ctx, "扁平化 PDF")
    changed = False
    for path in _pdf_files(ctx):
        ctx.check_cancel()
        doc = fitz.open(path)
        n_annot = 0
        for page in doc:
            page.clean_contents()
            annots = list(page.annots()) if page.annots() else []
            for a in annots:
                a.delete()
                n_annot += 1
        if save_inplace(ctx, undo, path, doc.save, doc.close):
            changed = True
            ctx.ok(path, "已扁平化（合并内容流，删除注释 %d 个）" % n_annot)
    undo.finalize(changed=changed)


register(Feature(
    id="pdf_flatten",
    name="扁平化 PDF",
    category=CATEGORY,
    desc="批量将 PDF 的所有元素合并到单个图层中，将复杂的交互式文档转换为简单的 PDF 文件。",
    input_mode=MODE_FILES,
    accepted_exts=PDF_EXTS,
    run=_run_pdf_flatten,
))


# ════════ 2. 添加 PDF 页眉页脚 ════════

def _run_add_pdf_header_footer(ctx):
    if not _require_fitz(ctx):
        return
    L = lambda k: str(ctx.params.get(k, "") or "")
    size = float(ctx.params.get("size", 10) or 10)
    undo = RunUndo(ctx, "添加 PDF 页眉页脚")
    changed = False
    for path in _pdf_files(ctx):
        ctx.check_cancel()
        doc = fitz.open(path)
        total = doc.page_count
        for page in doc:
            w = page.rect.width
            ph = page.rect.height
            pno = page.number + 1
            hl, hc, hr = L("header_left"), L("header_center"), L("header_right")
            fl, fc, fr = L("footer_left"), L("footer_center"), L("footer_right")
            if hl:
                _insert_text(page, fitz.Point(36, 18), _sub_page_numbers(hl, pno, total), size)
            if hc:
                _insert_text(page, fitz.Point(max(36, w / 2 - 40), 18),
                             _sub_page_numbers(hc, pno, total), size)
            if hr:
                _insert_text(page, fitz.Point(max(36, w - 90), 18),
                             _sub_page_numbers(hr, pno, total), size)
            if fl:
                _insert_text(page, fitz.Point(36, ph - 30), _sub_page_numbers(fl, pno, total), size)
            if fc:
                _insert_text(page, fitz.Point(max(36, w / 2 - 40), ph - 30),
                             _sub_page_numbers(fc, pno, total), size)
            if fr:
                _insert_text(page, fitz.Point(max(36, w - 90), ph - 30),
                             _sub_page_numbers(fr, pno, total), size)
        if save_inplace(ctx, undo, path, doc.save, doc.close):
            changed = True
            ctx.ok(path, "已添加页眉页脚")
    undo.finalize(changed=changed)


register(Feature(
    id="add_pdf_header_footer",
    name="添加 PDF 页眉页脚",
    category=CATEGORY,
    desc="批量给 PDF 文件添加页眉与页脚，支持嵌入页码（&P 当前页，&N 总页数）。",
    input_mode=MODE_FILES,
    accepted_exts=PDF_EXTS,
    params=[
        Param("header_left", "页眉-左", PARAM_TEXT, ""),
        Param("header_center", "页眉-中", PARAM_TEXT, ""),
        Param("header_right", "页眉-右", PARAM_TEXT, ""),
        Param("footer_left", "页脚-左", PARAM_TEXT, ""),
        Param("footer_center", "页脚-中", PARAM_TEXT, ""),
        Param("footer_right", "页脚-右", PARAM_TEXT, "",
              help="嵌入页码：&P = 当前页，&N = 总页数，如 &P / &N"),
        Param("size", "字号(pt)", PARAM_INT, 10),
    ],
    run=_run_add_pdf_header_footer,
))


# ════════ 3. 删除 PDF 页眉页脚 ════════

def _run_remove_pdf_header_footer(ctx):
    if not _require_fitz(ctx):
        return
    undo = RunUndo(ctx, "删除 PDF 页眉页脚")
    changed = False
    for path in _pdf_files(ctx):
        ctx.check_cancel()
        doc = fitz.open(path)
        for page in doc:
            r = page.rect
            page.add_redact_annot(fitz.Rect(0, 0, r.width, _HF_BAND))
            page.add_redact_annot(fitz.Rect(0, r.height - _HF_BAND, r.width, r.height))
            page.apply_redactions(**_redact_kwargs())
        if save_inplace(ctx, undo, path, doc.save, doc.close):
            changed = True
            ctx.ok(path, "已清除页眉页脚区域文字")
    undo.finalize(changed=changed)


register(Feature(
    id="remove_pdf_header_footer",
    name="删除 PDF 页眉页脚",
    category=CATEGORY,
    desc="批量删除 PDF 文件中的页眉和页脚（清除上下页边距带内的文字，不动图片与矢量线）。",
    input_mode=MODE_FILES,
    accepted_exts=PDF_EXTS,
    run=_run_remove_pdf_header_footer,
))


# ════════ 4. 添加 PDF 页面链接 ════════

def _run_add_pdf_page_link(ctx):
    if not _require_fitz(ctx):
        return
    url = str(ctx.params.get("url", "") or "").strip()
    if not url:
        for path in ctx.paths:
            ctx.fail(path, "需要指定跳转网址")
        return
    if not url.startswith(("http://", "https://")):
        url = "https://" + url
    undo = RunUndo(ctx, "添加 PDF 页面链接")
    changed = False
    for path in _pdf_files(ctx):
        ctx.check_cancel()
        doc = fitz.open(path)
        for page in doc:
            page.insert_link({"kind": fitz.LINK_URI, "uri": url, "from": page.rect})
        if save_inplace(ctx, undo, path, doc.save, doc.close):
            changed = True
            ctx.ok(path, "整页链接 → %s" % url)
    undo.finalize(changed=changed)


register(Feature(
    id="add_pdf_page_link",
    name="添加 PDF 页面链接",
    category=CATEGORY,
    desc="批量给 PDF 的整个页面添加一个网址链接，单击页面任意位置跳转到指定网址。",
    input_mode=MODE_FILES,
    accepted_exts=PDF_EXTS,
    params=[Param("url", "跳转网址", PARAM_TEXT, "")],
    run=_run_add_pdf_page_link,
))


# ════════ 5. 删除 PDF 中的图片 ════════

def _run_remove_pdf_images(ctx):
    if not _require_fitz(ctx):
        return
    undo = RunUndo(ctx, "删除 PDF 中的图片")
    changed = False
    for path in _pdf_files(ctx):
        ctx.check_cancel()
        doc = fitz.open(path)
        n = 0
        for page in doc:
            for xref, *_ in page.get_images(full=True):
                try:
                    page.delete_image(xref)
                    n += 1
                except Exception:
                    continue
        if save_inplace(ctx, undo, path, doc.save, doc.close):
            changed = True
            ctx.ok(path, "删除 %d 张图片" % n)
    undo.finalize(changed=changed)


register(Feature(
    id="remove_pdf_images",
    name="删除 PDF 中的图片",
    category=CATEGORY,
    desc="批量删除 PDF 文件中的图片。",
    input_mode=MODE_FILES,
    accepted_exts=PDF_EXTS,
    run=_run_remove_pdf_images,
))


# ════════ 6. 取消 PDF 中的链接 ════════

def _run_remove_pdf_links(ctx):
    if not _require_fitz(ctx):
        return
    undo = RunUndo(ctx, "取消 PDF 中的链接")
    changed = False
    for path in _pdf_files(ctx):
        ctx.check_cancel()
        doc = fitz.open(path)
        n = 0
        for page in doc:
            for link in page.get_links():
                try:
                    page.delete_link(link)
                    n += 1
                except Exception:
                    continue
        if save_inplace(ctx, undo, path, doc.save, doc.close):
            changed = True
            ctx.ok(path, "取消 %d 个链接" % n)
    undo.finalize(changed=changed)


register(Feature(
    id="remove_pdf_links",
    name="取消 PDF 中的链接",
    category=CATEGORY,
    desc="批量取消 PDF 文件中的链接，防止单击跳转。",
    input_mode=MODE_FILES,
    accepted_exts=PDF_EXTS,
    run=_run_remove_pdf_links,
))


# ════════ 7. 彩色 PDF 转黑白 ════════

def _grayscale_images(doc):
    """1.24.x 无 Document.recolor 时的回落：逐页把嵌入图重建为灰度。
    best-effort：单图失败跳过；矢量颜色不受影响（该版本 API 限制）。"""
    seen = set()
    for page in doc:
        for img in page.get_images(full=True):
            xref = img[0]
            if xref <= 3 or xref in seen:
                continue
            seen.add(xref)
            try:
                pix = fitz.Pixmap(doc, xref)
                if pix.colorspace is not None and pix.n - (1 if pix.alpha else 0) > 1:
                    pix = fitz.Pixmap(fitz.csGRAY, pix)
                for rect in page.get_image_rects(xref):
                    page.delete_image(xref)
                    page.insert_image(rect, pixmap=pix)
            except Exception:
                continue  # best-effort：跳过无法转换的单图


def _run_remove_pdf_color(ctx):
    if not _require_fitz(ctx):
        return
    undo = RunUndo(ctx, "PDF 彩色转黑白")
    changed = False
    for path in _pdf_files(ctx):
        ctx.check_cancel()
        doc = fitz.open(path)
        if hasattr(type(doc), "recolor"):  # 1.24.12+/1.28 全量灰度
            doc.recolor(components=1)
        else:  # 1.24.11 回落：嵌入图灰度
            _grayscale_images(doc)
        if save_inplace(ctx, undo, path, doc.save, doc.close):
            changed = True
            ctx.ok(path, "已转为黑白")
    undo.finalize(changed=changed)


register(Feature(
    id="remove_pdf_color",
    name="彩色 PDF 转换为黑白色",
    category=CATEGORY,
    desc="批量将彩色的 PDF 转换为黑白色，从而提高打印速度。",
    input_mode=MODE_FILES,
    accepted_exts=PDF_EXTS,
    run=_run_remove_pdf_color,
))


# ════════ 8. 删除 PDF 空白页面 ════════

def _run_remove_pdf_empty(ctx):
    if not _require_fitz(ctx):
        return
    undo = RunUndo(ctx, "删除 PDF 空白页")
    changed = False
    for path in _pdf_files(ctx):
        ctx.check_cancel()
        doc = fitz.open(path)
        blank = []
        for page in doc:
            has_text = bool(page.get_text().strip())
            has_img = bool(page.get_images())
            has_draw = bool(page.get_drawings())
            if not (has_text or has_img or has_draw):
                blank.append(page.number)
        if blank:
            doc.delete_pages(sorted(blank, reverse=True))
        if save_inplace(ctx, undo, path, doc.save, doc.close):
            changed = True
            ctx.ok(path, "删除空白页 %d 张" % len(blank))
    undo.finalize(changed=changed)


register(Feature(
    id="remove_pdf_empty",
    name="删除 PDF 空白页面",
    category=CATEGORY,
    desc="批量删除 PDF 中既无文字、也无图片与图形的空白页面。",
    input_mode=MODE_FILES,
    accepted_exts=PDF_EXTS,
    run=_run_remove_pdf_empty,
))


# ════════ 分发 handler：指定页删除/替换、插入 ════════

def _make_pdf_from_text(text_source):
    """把文本源生成新 PDF（逐行一页）。"""
    lines = []
    if text_source and os.path.isfile(text_source):
        with open(text_source, "r", encoding="utf-8", errors="replace") as f:
            lines = f.read().splitlines()
    elif isinstance(text_source, str) and text_source:
        lines = text_source.splitlines()
    doc = fitz.open()
    for ln in lines:
        p = doc.new_page()
        _insert_text(p, fitz.Point(72, 100), ln[:120], 11.0)
    return doc


def pdf_page_replace(ctx, path, pages_spec, mode, source):
    """删除/替换 PDF 指定页（1-based 逗号分隔）。replace: source 为 PDF 或文本文件。"""
    if not _require_fitz(ctx):
        return False, "未安装 pymupdf"
    try:
        pages = [int(x) for x in str(pages_spec).replace("，", ",").split(",") if x.strip()]
    except ValueError:
        return False, "页码格式错误"
    undo = RunUndo(ctx, "替换/删除 PDF 页")
    src_doc = None
    if mode == "replace" and source:
        if not os.path.isfile(source):
            return False, "替换内容文件不存在"
        if source.lower().endswith(".pdf"):
            src_doc = fitz.open(source)
        else:
            src_doc = _make_pdf_from_text(source)
    doc = fitz.open(path)
    total = doc.page_count
    valid = [p - 1 for p in pages if 1 <= p <= total]
    if not valid:
        doc.close()
        if src_doc:
            src_doc.close()
        return False, "指定页超出范围（共 %d 页）" % total
    if src_doc:
        at = min(valid)
        n_new = src_doc.page_count
        if n_new:
            doc.insert_pdf(src_doc, start_at=at)
            # 插入后原目标页索引右移 n_new
            doc.delete_pages([i + n_new for i in sorted(valid)])
        else:
            doc.delete_pages(sorted(valid, reverse=True))
    else:
        doc.delete_pages(sorted(valid, reverse=True))
    save_inplace(ctx, undo, path, doc.save, doc.close)
    if src_doc:
        src_doc.close()
    undo.finalize(changed=True)
    return True, "处理 %d 页" % len(valid)


def pdf_page_insert(ctx, path, position, source):
    """在 position（1-based 之前插入）插入页；source 为 PDF 或文本。"""
    if not _require_fitz(ctx):
        return False, "未安装 pymupdf"
    pos = int(position or 0)
    undo = RunUndo(ctx, "插入 PDF 页")
    doc = fitz.open(path)
    at = max(0, min(pos - 1, doc.page_count))
    n_new = 0
    if source and os.path.isfile(source):
        src_doc = fitz.open(source) if source.lower().endswith(".pdf") \
            else _make_pdf_from_text(source)
        n_new = src_doc.page_count
        if n_new:
            doc.insert_pdf(src_doc, start_at=at)
        else:
            doc.new_page(pno=at)
        src_doc.close()
    else:
        doc.new_page(pno=at)
        n_new = 1
    save_inplace(ctx, undo, path, doc.save, doc.close)
    undo.finalize(changed=True)
    return True, "已在第 %d 页前插入 %d 页" % (at + 1, n_new)
