"""B2c Excel 族 —— 页眉页脚 / 图片 / 空白 / 公式 / 重复行 / Sheet 增删替换（8 个功能）。

分发 handler（excel_replace / excel_template / excel_sheet_replace /
excel_sheet_insert / excel_qr_strip 等）供 content_dispatch 跨族调用。
"""

import os

from openpyxl import load_workbook
from openpyxl.worksheet.header_footer import _HeaderFooterPart

from features.registry import (
    Feature, Param, register,
    MODE_FILES,
    PARAM_TEXT, PARAM_INT, PARAM_BOOL, PARAM_CHOICE, PARAM_FILE,
)
from features.content_common import RunUndo, save_inplace

CATEGORY = "文件内容"

EXCEL_EXTS = [".xlsx"]


# ════════ 1. 添加 Excel 页眉页脚 ════════

def _run_add_excel_header_footer(ctx):
    L = lambda k: str(ctx.params.get(k, "") or "")
    undo = RunUndo(ctx, "添加 Excel 页眉页脚")
    changed = False
    for path in _xlsx_files(ctx):
        ctx.check_cancel()
        wb = load_workbook(path)
        n = 0
        for ws in wb.worksheets:
            hf = ws.HeaderFooter
            hl, hc, hr = L("header_left"), L("header_center"), L("header_right")
            fl, fc, fr = L("footer_left"), L("footer_center"), L("footer_right")
            odd_h, odd_f = hf.oddHeader, hf.oddFooter
            if any((hl, hc, hr)):
                odd_h.left = _HeaderFooterPart(text=hl) if hl else odd_h.left
                odd_h.center = _HeaderFooterPart(text=hc) if hc else odd_h.center
                odd_h.right = _HeaderFooterPart(text=hr) if hr else odd_h.right
                n += 1
            if any((fl, fc, fr)):
                odd_f.left = _HeaderFooterPart(text=fl) if fl else odd_f.left
                odd_f.center = _HeaderFooterPart(text=fc) if fc else odd_f.center
                odd_f.right = _HeaderFooterPart(text=fr) if fr else odd_f.right
                n += 1
        if save_inplace(ctx, undo, path, wb.save):
            changed = True
            ctx.ok(path, "已写入 %d 项页眉页脚" % n)
    undo.finalize(changed=changed)


def _xlsx_files(ctx):
    out = []
    for p in ctx.paths:
        if os.path.isfile(p):
            out.append(p)
        else:
            from features.registry import collect_files
            out.extend(collect_files([p], recursive=False))
    return out


register(Feature(
    id="add_excel_header_footer",
    name="添加 Excel 页眉页脚",
    category=CATEGORY,
    desc="批量给 Excel 文件添加页眉与页脚，支持嵌入页码。",
    input_mode=MODE_FILES,
    accepted_exts=EXCEL_EXTS,
    params=[
        Param("header_left", "页眉-左", PARAM_TEXT, ""),
        Param("header_center", "页眉-中", PARAM_TEXT, ""),
        Param("header_right", "页眉-右", PARAM_TEXT, ""),
        Param("footer_left", "页脚-左", PARAM_TEXT, ""),
        Param("footer_center", "页脚-中", PARAM_TEXT, ""),
        Param("footer_right", "页脚-右", PARAM_TEXT, "",
              help="页码嵌入：页脚任意栏填 &P = 当前页，&N = 总页数，如 &P / &N"),
    ],
    run=_run_add_excel_header_footer,
))


# ════════ 2. 删除 Excel 页眉页脚 ════════

def _run_remove_excel_header_footer(ctx):
    undo = RunUndo(ctx, "删除 Excel 页眉页脚")
    changed = False
    for path in _xlsx_files(ctx):
        ctx.check_cancel()
        wb = load_workbook(path)
        n = 0
        for ws in wb.worksheets:
            hf = ws.HeaderFooter
            for item in (hf.oddHeader, hf.oddFooter, hf.evenHeader,
                         hf.evenFooter, hf.firstHeader, hf.firstFooter):
                for part in (item.left, item.center, item.right):
                    if part is not None and part.text:
                        part.text = None
                        n += 1
        if save_inplace(ctx, undo, path, wb.save):
            changed = True
            ctx.ok(path, "已清空 %d 项页眉页脚" % n)
    undo.finalize(changed=changed)


register(Feature(
    id="remove_excel_header_footer",
    name="删除 Excel 页眉页脚",
    category=CATEGORY,
    desc="批量删除 Excel 文件中的页眉与页脚。",
    input_mode=MODE_FILES,
    accepted_exts=EXCEL_EXTS,
    run=_run_remove_excel_header_footer,
))


# ════════ 3. 删除 Excel 中的图片 ════════

def _run_remove_excel_images(ctx):
    undo = RunUndo(ctx, "删除 Excel 中的图片")
    changed = False
    for path in _xlsx_files(ctx):
        ctx.check_cancel()
        wb = load_workbook(path)
        n = 0
        for ws in wb.worksheets:
            imgs = getattr(ws, "_images", None)
            if imgs:
                n += len(imgs)
                del imgs[:]
        if save_inplace(ctx, undo, path, wb.save):
            changed = True
            ctx.ok(path, "删除 %d 张图片" % n)
    undo.finalize(changed=changed)


register(Feature(
    id="remove_excel_images",
    name="删除 Excel 中的图片",
    category=CATEGORY,
    desc="批量删除 Excel 文件中的图片。",
    input_mode=MODE_FILES,
    accepted_exts=EXCEL_EXTS,
    run=_run_remove_excel_images,
))


# ════════ 4. 删除 Excel 空白内容 ════════

def _cell_empty(v):
    return v is None or (isinstance(v, str) and v.strip() == "")


def _run_remove_excel_empty(ctx):
    do_sheets = bool(ctx.params.get("del_sheets", True))
    do_rows = bool(ctx.params.get("del_rows", True))
    do_cols = bool(ctx.params.get("del_cols", True))
    undo = RunUndo(ctx, "删除 Excel 空白内容")
    changed = False
    for path in _xlsx_files(ctx):
        ctx.check_cancel()
        wb = load_workbook(path)
        stats = {"sheets": 0, "rows": 0, "cols": 0}
        if do_rows or do_cols:
            for ws in wb.worksheets:
                if do_rows:
                    empty_idx = []
                    for r in range(1, (ws.max_row or 0) + 1):
                        if all(_cell_empty(c.value) for c in ws[r]):
                            empty_idx.append(r)
                    for r in sorted(empty_idx, reverse=True):
                        ws.delete_rows(r, 1)
                    stats["rows"] += len(empty_idx)
                if do_cols:
                    empty_idx = []
                    for col in range(1, (ws.max_column or 0) + 1):
                        letter = ws.cell(row=1, column=col).column_letter
                        if all(_cell_empty(c.value) for c in ws[letter]):
                            empty_idx.append(col)
                    for c in sorted(empty_idx, reverse=True):
                        ws.delete_cols(c, 1)
                    stats["cols"] += len(empty_idx)
        if do_sheets:
            # 保留第一张表（Excel 至少需要一张工作表）
            for ws in list(wb.worksheets[1:]):
                has_data = any(
                    not _cell_empty(c.value)
                    for row in ws.iter_rows() for c in row
                )
                if not has_data:
                    wb.remove(ws)
                    stats["sheets"] += 1
        if save_inplace(ctx, undo, path, wb.save):
            changed = True
            ctx.ok(path, "删除 表%d 行%d 列%d" % (stats["sheets"], stats["rows"], stats["cols"]))
    undo.finalize(changed=changed)


register(Feature(
    id="remove_excel_empty",
    name="删除 Excel 空白内容",
    category=CATEGORY,
    desc="批量删除 Excel 文档中的空白工作表、空白行和空白列。",
    input_mode=MODE_FILES,
    accepted_exts=EXCEL_EXTS,
    params=[
        Param("del_sheets", "删除空白工作表", PARAM_BOOL, True),
        Param("del_rows", "删除空白行", PARAM_BOOL, True),
        Param("del_cols", "删除空白列", PARAM_BOOL, True),
    ],
    run=_run_remove_excel_empty,
))


# ════════ 5. 删除 Excel 公式（保留计算值） ════════

def _run_remove_excel_formula(ctx):
    undo = RunUndo(ctx, "删除 Excel 公式")
    changed = False
    for path in _xlsx_files(ctx):
        ctx.check_cancel()
        # data_only=True：公式单元格读取缓存计算值；保存后写为字面值
        wb = load_workbook(path, data_only=True)
        wb.calculation.fullCalcOnLoad = False
        n = 0
        for ws in wb.worksheets:
            for row in ws.iter_rows():
                for c in row:
                    if c.data_type == "f" or (isinstance(c.value, str) and c.value.startswith("=")):
                        n += 1
        if save_inplace(ctx, undo, path, wb.save):
            changed = True
            ctx.ok(path, "公式 %d 个已转为值" % n)
    undo.finalize(changed=changed)


register(Feature(
    id="remove_excel_formula",
    name="删除 Excel 公式",
    category=CATEGORY,
    desc="批量删除 Excel 中的公式，保留计算后的结果。",
    input_mode=MODE_FILES,
    accepted_exts=EXCEL_EXTS,
    run=_run_remove_excel_formula,
))


# ════════ 6. 删除 Excel 重复行 ════════

def _run_remove_excel_repeat(ctx):
    keep = ctx.params.get("keep", "first")  # first | last
    undo = RunUndo(ctx, "删除 Excel 重复行")
    changed = False
    for path in _xlsx_files(ctx):
        ctx.check_cancel()
        wb = load_workbook(path)
        total = 0
        for ws in wb.worksheets:
            rows = []
            for r in range(1, (ws.max_row or 0) + 1):
                rows.append(tuple(
                    (c.value if not _cell_empty(c.value) else None)
                    for c in ws[r]
                ))
            keep_idx = set()
            if keep == "first":
                seen = set()
                for i, key in enumerate(rows):
                    if key not in seen:
                        seen.add(key)
                        keep_idx.add(i)
            else:
                seen = set()
                for i in range(len(rows) - 1, -1, -1):
                    key = rows[i]
                    if key not in seen:
                        seen.add(key)
                        keep_idx.add(i)
            for i in sorted([i for i in range(len(rows)) if i not in keep_idx], reverse=True):
                ws.delete_rows(i + 1, 1)
            total += len(rows) - len(keep_idx)
        if save_inplace(ctx, undo, path, wb.save):
            changed = True
            ctx.ok(path, "删除重复行 %d 行" % total)
    undo.finalize(changed=changed)


register(Feature(
    id="remove_excel_repeat",
    name="删除 Excel 重复行",
    category=CATEGORY,
    desc="批量删除 Excel 中多余的重复行。",
    input_mode=MODE_FILES,
    accepted_exts=EXCEL_EXTS,
    params=[Param("keep", "保留", PARAM_CHOICE, "first",
                   options=[("first", "保留首次出现"), ("last", "保留末次出现")])],
    run=_run_remove_excel_repeat,
))


# ════════ 7. 删除或替换 Excel 的 Sheet ════════

def _sheet_names_spec(spec):
    """解析 Sheet 名称规格 "Sales,Stock" / "all" -> 名称列表（按工作簿中顺序）。"""
    spec = str(spec or "").strip()
    if spec.lower() == "all":
        return "all"
    return [s.strip() for s in spec.split(",") if s.strip()]


def _run_replace_excel_sheet(ctx):
    spec = _sheet_names_spec(ctx.params.get("sheets", ""))
    mode = ctx.params.get("mode", "delete")
    source = str(ctx.params.get("source", "") or "")
    source_sheet = str(ctx.params.get("source_sheet", "") or "")
    undo = RunUndo(ctx, "删除或替换 Excel 的 Sheet")
    changed = False
    for path in _xlsx_files(ctx):
        ctx.check_cancel()
        wb = load_workbook(path)
        names = list(wb.sheetnames)
        if spec == "all":
            targets = names[:]
        else:
            targets = [n for n in names if n in spec]
            missing = [n for n in spec if n not in names]
            if missing:
                ctx.skip(path, "不存在的 Sheet: %s" % ",".join(missing))
                continue
        if mode == "replace":
            if not source or not os.path.isfile(source):
                ctx.fail(path, "替换模式需要源 Excel 文件")
                continue
            swb = load_workbook(source, data_only=True)
            src_ws = swb[source_sheet] if source_sheet in swb.sheetnames else swb.worksheets[0]
            for name in targets:
                idx = wb.sheetnames.index(name)
                wb.remove(wb[name])
                new_ws = wb.create_sheet(title=name, index=idx)
                for row in src_ws.iter_rows():
                    for c in row:
                        nc = new_ws.cell(row=c.row, column=c.column, value=c.value)
                        if c.number_format:
                            nc.number_format = c.number_format
        else:
            if len(targets) == len(names):
                targets = targets[:-1]  # Excel 至少保留一张表
            for name in targets:
                wb.remove(wb[name])
        if save_inplace(ctx, undo, path, wb.save):
            changed = True
            ctx.ok(path, "已%s %d 张 Sheet" % (mode, len(targets)))
    undo.finalize(changed=changed)


register(Feature(
    id="replace_excel_sheet",
    name="删除或替换 Excel 的 Sheet",
    category=CATEGORY,
    desc="批量删除 Excel 中的指定 Sheet 或将 Excel 中的指定 Sheet 替换为新内容。",
    input_mode=MODE_FILES,
    accepted_exts=EXCEL_EXTS,
    params=[
        Param("sheets", "目标 Sheet（逗号分隔，或 all）", PARAM_TEXT, "",
              help="按工作表名称指定，多个用逗号分隔"),
        Param("mode", "操作", PARAM_CHOICE, "delete",
              options=[("delete", "删除指定 Sheet"), ("replace", "用源文件工作表替换")]),
        Param("source", "源 Excel 文件", PARAM_FILE, "",
              help="替换模式：从该文件的某张工作表拷贝内容"),
        Param("source_sheet", "源工作表", PARAM_TEXT, "",
              help="留空 = 源文件第一张工作表；替换时仅拷贝值与单元格格式"),
    ],
    run=_run_replace_excel_sheet,
))


# ════════ 8. 在指定位置插入 Sheet ════════

def _run_insert_excel_sheet(ctx):
    position = int(ctx.params.get("position", 0) or 0)   # 1-based；0 = 开头
    name = str(ctx.params.get("name", "") or "").strip()
    undo = RunUndo(ctx, "插入 Sheet")
    changed = False
    for path in _xlsx_files(ctx):
        ctx.check_cancel()
        wb = load_workbook(path)
        n = len(wb.sheetnames)
        idx = max(0, min(position, n))
        title = name or ("Sheet%d" % (n + 1))
        k = 1
        while title in wb.sheetnames:
            title = "%s%d" % (name or "Sheet%d" % (n + 1), k)
            k += 1
        wb.create_sheet(title=title, index=idx)
        if save_inplace(ctx, undo, path, wb.save):
            changed = True
            ctx.ok(path, "已插入工作表 %s" % title)
    undo.finalize(changed=changed)


register(Feature(
    id="insert_excel_sheet",
    name="在 Excel 的指定位置插入 Sheet",
    category=CATEGORY,
    desc="批量在 Excel 中的指定位置插入 Sheet。",
    input_mode=MODE_FILES,
    accepted_exts=EXCEL_EXTS,
    params=[
        Param("position", "插入位置（第几张表之前，0=开头）", PARAM_INT, 0),
        Param("name", "新表名（留空自动编号）", PARAM_TEXT, ""),
    ],
    run=_run_insert_excel_sheet,
))
