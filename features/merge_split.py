"""B5「合并拆分」族 —— 13 个功能（对标 wodeabc /MERGE_SPLIT_TAB）。

拆分：文本/CSV 按行数；PDF 按页数（pypdf）；Excel 按 Sheet 数或行数（openpyxl）；
Word 按指定节数拆（复制副本 → 复用 B2 的 word_page_replace 删补集节）；
PPT 按幻灯片页数拆（复制副本 → 复用 B2 的 _drop_slides 删补集页）。
合并：文本/CSV 顺序拼接（CSV 可选表头去重：首个文件保留表头，其余跳过首行）；
PDF 按文件顺序追加（pypdf）；Word 用 docxcompose Composer 合并（保留样式与编号连续性）；
Excel 多文件 Sheet 依次追加（重名 Sheet 自动加后缀）；PPT 走 OOXML 包级合并
（slide XML + 关联 parts 递归复制进目标包）；图片用 Pillow 垂直/网格拼合。

诚实边界（总方案 §0.5）：
- Word 拆分粒度为「节（分节符）」—— docx 按物理页精确拆分无原生开源方案，
  如实标注，不假装按页精确拆。
- Excel 拆分/合并复制值 + 基础样式（字体/填充/边框/对齐/数字格式/行高列宽/合并单元格），
  不要求完整格式保真；按行数拆分时跨块的合并单元格不保留。
- PPT 合并复制幻灯片的全部内容（含图片/图表等关联 parts），但幻灯片版式重定向到
  目标文件已有版式（占位符外观随目标主题），备注页不随页迁移。
- .doc/.xls/.ppt 旧二进制格式不在支持范围（开源库仅处理 OOXML），执行时如实跳过。
"""

import csv as _csv
import io
import os
import posixpath
import re
import shutil
import zipfile

from features.registry import (
    Feature, Param, register,
    MODE_FILES,
    PARAM_TEXT, PARAM_INT, PARAM_BOOL, PARAM_CHOICE,
    collect_files,
)
from features.content_common import (
    RunUndo, read_text, detect_encoding, TEXT_ENCODINGS,
)

CATEGORY = "合并拆分"

_WORD_EXTS = [".docx"]
_EXCEL_EXTS = [".xlsx"]
_CSV_EXTS = [".csv"]
_PPT_EXTS = [".pptx"]
_PDF_EXTS = [".pdf"]
_TEXT_EXTS = [".txt", ".log", ".md", ".html", ".htm", ".xml", ".ini",
              ".json", ".yaml", ".yml", ".tsv"]
_IMAGE_EXTS = [".png", ".jpg", ".jpeg", ".bmp", ".gif", ".webp", ".tiff"]


# ════════ 通用辅助 ════════

def _int_param(ctx, key, default=1):
    """参数取整；无效返回 0（调用方据以报参数错误）。"""
    raw = ctx.params.get(key, default)
    try:
        v = int(str(raw).strip())
    except (TypeError, ValueError):
        return 0
    return v


def _bool_param(ctx, key, default=True):
    v = ctx.params.get(key, default)
    if isinstance(v, str):
        return v.strip().lower() in ("true", "1", "yes", "是")
    return bool(v)


def _bad_size(ctx, key, label):
    """size 参数非法时统一报错；返回 True 表示已报错应终止。"""
    n = _int_param(ctx, key, 0)
    if n < 1:
        for p in ctx.paths:
            ctx.fail(p, "参数「%s」须为 ≥1 的整数" % label)
        return True
    return False


def _split_inputs(ctx, exts):
    """拆分功能输入展开：文件/文件夹 → 文件列表，按扩展名守卫（不匹配的 skip）。"""
    allowed = {e.lower() for e in exts}
    out = []
    for p in ctx.paths:
        if os.path.isfile(p):
            if os.path.splitext(p)[1].lower() not in allowed:
                ctx.skip(p, "不支持的文件类型（仅支持 %s）" % ", ".join(exts))
                continue
            out.append(p)
        elif os.path.isdir(p):
            for f in collect_files([p]):
                if os.path.splitext(f)[1].lower() in allowed:
                    out.append(f)
                else:
                    ctx.skip(f, "不支持的文件类型")
        else:
            ctx.skip(p, "路径不存在")
    return out


def _merge_groups(ctx, exts):
    """合并功能输入分组：文件夹各自成组；文件按父目录分组（同文件夹单独特处理语义）。

    返回 [(组目录, [文件列表])]，保持选择顺序。
    """
    allowed = {e.lower() for e in exts}
    groups = []
    index = {}

    def _add(folder, path):
        if os.path.splitext(path)[1].lower() not in allowed:
            ctx.skip(path, "不支持的文件类型（仅支持 %s）" % ", ".join(exts))
            return
        if folder in index:
            groups[index[folder]][1].append(path)
        else:
            index[folder] = len(groups)
            groups.append((folder, [path]))

    for p in ctx.paths:
        if os.path.isdir(p):
            files = [f for f in collect_files([p])
                     if os.path.splitext(f)[1].lower() in allowed]
            if not files:
                ctx.fail(p, "文件夹中没有可合并的文件")
                continue
            for f in files:
                _add(p, f)
        elif os.path.isfile(p):
            _add(os.path.dirname(p) or ".", p)
        else:
            ctx.skip(p, "路径不存在")
    return groups


def _unique_in(folder, name):
    """folder 下取不重名路径（与 registry.unique_rename 同语义，按文件夹寻址）。"""
    candidate = os.path.join(folder, name)
    stem, ext = os.path.splitext(name)
    n = 1
    while os.path.exists(candidate):
        candidate = os.path.join(folder, "%s(%d)%s" % (stem, n, ext))
        n += 1
    return candidate


def _part_path(src, i):
    """拆分产物路径：<stem>_part<001>.<ext>，与源文件同目录、防重名。"""
    stem = os.path.splitext(os.path.basename(src))[0]
    ext = os.path.splitext(src)[1].lower()
    return _unique_in(os.path.dirname(src), "%s_part%03d%s" % (stem, i, ext))


def _merge_out_path(folder, ext):
    """合并产物路径：<folder>/merged<ext>，防重名。"""
    return _unique_in(folder, "merged" + ext)


def _mark_group(ctx, files, out_path, verb):
    shown = os.path.basename(out_path)
    for f in files:
        ctx.ok(f, "%s → %s" % (verb, shown))


def _chunks(total, size):
    """把 1..total 切成每块 size 个的 [(start, end)]（1-based 闭区间）。"""
    return [(s, min(s + size - 1, total))
            for s in range(1, total + 1, size)]


# ════════ 文本拆分 / 合并 ════════

def _run_text_split(ctx):
    if _bad_size(ctx, "lines_per_file", "每文件行数"):
        return
    n = _int_param(ctx, "lines_per_file", 1)
    undo = RunUndo(ctx, "文本拆分成多个文件")
    done = False
    for path in _split_inputs(ctx, _TEXT_EXTS):
        ctx.check_cancel()
        try:
            text, enc = read_text(path, str(ctx.params.get("encoding", "auto")))
        except Exception as e:
            ctx.fail(path, "读取失败: %s" % e)
            continue
        lines = text.splitlines()
        if len(lines) <= n:
            ctx.skip(path, "共 %d 行，不足拆分（每文件 %d 行）" % (len(lines), n))
            continue
        sep = "\r\n" if "\r\n" in text else "\n"
        tail = sep if text.endswith(("\n", "\r")) else ""
        parts = []
        for i, s in enumerate(range(0, len(lines), n), 1):
            out = _part_path(path, i)
            with open(out, "w", encoding=enc, newline="") as f:
                f.write(sep.join(lines[s:s + n]) + tail)
            undo.created(out)
            parts.append(os.path.basename(out))
        done = True
        ctx.ok(path, "拆分为 %d 个文件: %s%s"
               % (len(parts), ", ".join(parts[:3]),
                  " 等" if len(parts) > 3 else ""))
    undo.finalize(changed=done)


def _run_text_merge(ctx):
    undo = RunUndo(ctx, "文本合并成单个文件")
    done = False
    for folder, files in _merge_groups(ctx, _TEXT_EXTS):
        ctx.check_cancel()
        if len(files) < 2:
            for f in files:
                ctx.skip(f, "该目录下仅 1 个文件，无需合并")
            continue
        merged = ""
        out_enc = "utf-8"
        try:
            for f in files:
                text, enc = read_text(f, str(ctx.params.get("encoding", "auto")))
                if not merged:
                    out_enc = enc
                elif not merged.endswith("\n"):
                    merged += "\n"
                merged += text
        except Exception as e:
            for f in files:
                ctx.fail(f, "读取失败: %s" % e)
            continue
        out = _merge_out_path(folder, ".txt")
        try:
            with open(out, "w", encoding=out_enc, newline="") as f:
                f.write(merged)
        except Exception as e:
            for f in files:
                ctx.fail(f, "写入失败: %s" % e)
            continue
        undo.created(out)
        done = True
        _mark_group(ctx, files, out, "已合并 %d 个文件" % len(files))
    undo.finalize(changed=done)


# ════════ CSV 拆分 / 合并 ════════

def _read_csv(path, enc):
    """读 CSV 为行列表（csv 模块正确处理引号内换行）。返回 (rows, 实际编码)。"""
    text, enc = read_text(path, enc)
    return list(_csv.reader(io.StringIO(text))), enc


def _run_csv_split(ctx):
    if _bad_size(ctx, "lines_per_file", "每文件行数"):
        return
    n = _int_param(ctx, "lines_per_file", 1)
    keep_header = _bool_param(ctx, "keep_header", True)
    undo = RunUndo(ctx, "CSV 拆分成多个文件")
    done = False
    for path in _split_inputs(ctx, _CSV_EXTS):
        ctx.check_cancel()
        try:
            rows, enc = _read_csv(path, str(ctx.params.get("encoding", "auto")))
        except Exception as e:
            ctx.fail(path, "读取失败: %s" % e)
            continue
        header = None
        data = rows
        if keep_header and len(rows) >= 2:
            header, data = rows[0], rows[1:]
        if len(data) <= n:
            ctx.skip(path, "共 %d 行数据，不足拆分（每文件 %d 行）" % (len(data), n))
            continue
        parts = []
        for i, s in enumerate(range(0, len(data), n), 1):
            out = _part_path(path, i)
            with open(out, "w", encoding=enc, newline="") as f:
                w = _csv.writer(f)
                if header is not None:
                    w.writerow(header)
                w.writerows(data[s:s + n])
            undo.created(out)
            parts.append(os.path.basename(out))
        done = True
        ctx.ok(path, "拆分为 %d 个文件: %s%s"
               % (len(parts), ", ".join(parts[:3]),
                  " 等" if len(parts) > 3 else ""))
    undo.finalize(changed=done)


def _run_csv_merge(ctx):
    dedupe_header = _bool_param(ctx, "dedupe_header", True)
    undo = RunUndo(ctx, "CSV 合并成单个文件")
    done = False
    for folder, files in _merge_groups(ctx, _CSV_EXTS):
        ctx.check_cancel()
        if len(files) < 2:
            for f in files:
                ctx.skip(f, "该目录下仅 1 个文件，无需合并")
            continue
        rows_all = []
        out_enc = "utf-8"
        err = None
        for i, f in enumerate(files):
            try:
                rows, enc = _read_csv(f, str(ctx.params.get("encoding", "auto")))
            except Exception as e:
                err = "读取失败: %s" % e
                break
            if i == 0:
                out_enc = enc
            elif dedupe_header and rows:
                rows = rows[1:]     # 表头去重：首个文件保留表头，其余跳过首行
            rows_all.extend(rows)
        if err:
            for f in files:
                ctx.fail(f, err)
            continue
        if not rows_all:
            for f in files:
                ctx.skip(f, "所有文件均为空")
            continue
        out = _merge_out_path(folder, ".csv")
        try:
            with open(out, "w", encoding=out_enc, newline="") as f:
                _csv.writer(f).writerows(rows_all)
        except Exception as e:
            for f in files:
                ctx.fail(f, "写入失败: %s" % e)
            continue
        undo.created(out)
        done = True
        _mark_group(ctx, files, out, "已合并 %d 个文件" % len(files))
    undo.finalize(changed=done)


# ════════ PDF 拆分 / 合并（pypdf） ════════

def _run_pdf_split(ctx):
    if _bad_size(ctx, "pages_per_file", "每文件页数"):
        return
    n = _int_param(ctx, "pages_per_file", 1)
    from pypdf import PdfReader, PdfWriter
    undo = RunUndo(ctx, "PDF 拆分成多个文件")
    done = False
    for path in _split_inputs(ctx, _PDF_EXTS):
        ctx.check_cancel()
        try:
            reader = PdfReader(path)
            total = len(reader.pages)
        except Exception as e:
            ctx.fail(path, "读取失败: %s" % e)
            continue
        if total <= n:
            ctx.skip(path, "共 %d 页，不足拆分（每文件 %d 页）" % (total, n))
            continue
        parts = []
        try:
            for i, (a, b) in enumerate(_chunks(total, n), 1):
                writer = PdfWriter()
                for k in range(a - 1, b):
                    writer.add_page(reader.pages[k])
                out = _part_path(path, i)
                with open(out, "wb") as f:
                    writer.write(f)
                undo.created(out)
                parts.append(os.path.basename(out))
        except Exception as e:
            ctx.fail(path, "拆分失败: %s" % e)
            continue
        done = True
        ctx.ok(path, "拆分为 %d 个文件: %s%s"
               % (len(parts), ", ".join(parts[:3]),
                  " 等" if len(parts) > 3 else ""))
    undo.finalize(changed=done)


def _run_pdf_merge(ctx):
    from pypdf import PdfWriter
    undo = RunUndo(ctx, "PDF 合并成单个文件")
    done = False
    for folder, files in _merge_groups(ctx, _PDF_EXTS):
        ctx.check_cancel()
        if len(files) < 2:
            for f in files:
                ctx.skip(f, "该目录下仅 1 个文件，无需合并")
            continue
        writer = PdfWriter()
        err = None
        try:
            for f in files:
                writer.append(f)
        except Exception as e:
            err = str(e)
        if err:
            for f in files:
                ctx.fail(f, "合并失败: %s" % err)
            continue
        out = _merge_out_path(folder, ".pdf")
        try:
            with open(out, "wb") as f:
                writer.write(f)
        except Exception as e:
            for f in files:
                ctx.fail(f, "写入失败: %s" % e)
            continue
        undo.created(out)
        done = True
        _mark_group(ctx, files, out, "已合并 %d 个文件" % len(files))
    undo.finalize(changed=done)


# ════════ Excel 拆分 / 合并（openpyxl，值 + 基础样式） ════════

def _copy_cell(src, dst):
    """复制单元格：值 + 数字格式 + 基础样式（字体/填充/边框/对齐）。"""
    dst.value = src.value
    dst.number_format = src.number_format
    if src.has_style:
        from copy import copy as _cpy
        dst.font = _cpy(src.font)
        dst.fill = _cpy(src.fill)
        dst.border = _cpy(src.border)
        dst.alignment = _cpy(src.alignment)


def _copy_dimensions(ws_src, ws_dst):
    for k, d in ws_src.column_dimensions.items():
        if d.width is not None:
            ws_dst.column_dimensions[k].width = d.width
    for k, d in ws_src.row_dimensions.items():
        if d.height is not None:
            ws_dst.row_dimensions[k].height = d.height


def _copy_sheet(ws_src, wb_dst, title, with_merge=True):
    """整表复制：值 + 基础样式 + 行高列宽（可选合并单元格）。返回新表。"""
    ws = wb_dst.create_sheet(title=title)
    for row in ws_src.iter_rows():
        for c in row:
            if c.value is None and not c.has_style:
                continue
            nc = ws.cell(row=c.row, column=c.column)
            _copy_cell(c, nc)
    if with_merge:
        for r in ws_src.merged_cells.ranges:
            ws.merge_cells(str(r))
    _copy_dimensions(ws_src, ws)
    ws.sheet_state = ws_src.sheet_state
    return ws


def _unique_title(wb, title):
    """Sheet 重名加 (2) (3) 后缀，保持 ≤31 字符。"""
    base = (title or "Sheet")[:31]
    t, n = base, 2
    while t in wb.sheetnames:
        suffix = "(%d)" % n
        t = base[:31 - len(suffix)] + suffix
        n += 1
    return t


def _run_excel_split(ctx):
    if _bad_size(ctx, "size", "拆分粒度"):
        return
    n = _int_param(ctx, "size", 1)
    mode = ctx.params.get("split_mode", "sheet")
    keep_header = _bool_param(ctx, "keep_header", True)
    from openpyxl import Workbook, load_workbook
    undo = RunUndo(ctx, "Excel 拆分成多个文件")
    done = False
    for path in _split_inputs(ctx, _EXCEL_EXTS):
        ctx.check_cancel()
        try:
            wb = load_workbook(path)
        except Exception as e:
            ctx.fail(path, "读取失败: %s" % e)
            continue
        parts = []
        try:
            if mode == "sheet":
                names = list(wb.sheetnames)
                if len(names) <= n:
                    ctx.skip(path, "共 %d 个 Sheet，不足拆分" % len(names))
                    continue
                for i, s in enumerate(range(0, len(names), n), 1):
                    out_wb = Workbook()
                    out_wb.remove(out_wb.active)
                    for t in names[s:s + n]:
                        _copy_sheet(wb[t], out_wb, t)
                    out = _part_path(path, i)
                    out_wb.save(out)
                    undo.created(out)
                    parts.append(os.path.basename(out))
            else:  # row：每个 Sheet 的数据行按 N 行切块
                tasks = []
                for ws in wb.worksheets:
                    if ws.max_row is None or ws.max_row < 1:
                        continue
                    rows = list(ws.iter_rows())
                    header = None
                    data = rows
                    if keep_header and len(rows) >= 2:
                        header, data = rows[0], rows[1:]
                    if not data:
                        continue
                    for s in range(0, len(data), n):
                        tasks.append((ws.title, header, data[s:s + n]))
                if len(tasks) <= 1:
                    ctx.skip(path, "数据行不足拆分（每文件 %d 行）" % n)
                    continue
                for i, (title, header, chunk) in enumerate(tasks, 1):
                    out_wb = Workbook()
                    out_wb.remove(out_wb.active)
                    ws_out = out_wb.create_sheet(title=title[:31])
                    r = 1
                    if header is not None:
                        for c in header:
                            nc = ws_out.cell(row=1, column=c.column)
                            _copy_cell(c, nc)
                        r = 2
                    for row_cells in chunk:
                        for c in row_cells:
                            if c.value is None and not c.has_style:
                                continue
                            nc = ws_out.cell(row=r, column=c.column)
                            _copy_cell(c, nc)
                        r += 1
                    _copy_dimensions(ws, ws_out)
                    out = _part_path(path, i)
                    out_wb.save(out)
                    undo.created(out)
                    parts.append(os.path.basename(out))
        except Exception as e:
            ctx.fail(path, "拆分失败: %s" % e)
            continue
        if parts:
            done = True
            ctx.ok(path, "拆分为 %d 个文件: %s%s"
                   % (len(parts), ", ".join(parts[:3]),
                      " 等" if len(parts) > 3 else ""))
    undo.finalize(changed=done)


def _run_excel_merge(ctx):
    from openpyxl import Workbook, load_workbook
    undo = RunUndo(ctx, "Excel 合并成单个文件")
    done = False
    for folder, files in _merge_groups(ctx, _EXCEL_EXTS):
        ctx.check_cancel()
        if len(files) < 2:
            for f in files:
                ctx.skip(f, "该目录下仅 1 个文件，无需合并")
            continue
        out_wb = Workbook()
        out_wb.remove(out_wb.active)
        err = None
        try:
            for f in files:
                wb = load_workbook(f)
                for ws in wb.worksheets:
                    _copy_sheet(ws, out_wb, _unique_title(out_wb, ws.title))
        except Exception as e:
            err = str(e)
        if err:
            for f in files:
                ctx.fail(f, "合并失败: %s" % err)
            continue
        out = _merge_out_path(folder, ".xlsx")
        try:
            out_wb.save(out)
        except Exception as e:
            for f in files:
                ctx.fail(f, "写入失败: %s" % e)
            continue
        undo.created(out)
        done = True
        _mark_group(ctx, files, out, "已合并 %d 个文件" % len(files))
    undo.finalize(changed=done)


# ════════ Word 拆分 / 合并 ════════

def _run_word_split(ctx):
    if _bad_size(ctx, "sections_per_file", "每文件节数"):
        return
    n = _int_param(ctx, "sections_per_file", 1)
    from docx import Document
    from features.content_word import word_page_replace
    undo = RunUndo(ctx, "Word 拆分成多个文件")
    done = False
    for path in _split_inputs(ctx, _WORD_EXTS):
        ctx.check_cancel()
        try:
            total = len(Document(path).sections)
        except Exception as e:
            ctx.fail(path, "读取失败: %s" % e)
            continue
        if total <= n:
            ctx.skip(path, "共 %d 节，不足拆分（Word 以「节/分节符」为拆分单位）" % total)
            continue
        parts = []
        ok_all = True
        for i, (a, b) in enumerate(_chunks(total, n), 1):
            out = _part_path(path, i)
            shutil.copy2(path, out)
            keep = set(range(a, b + 1))
            spec = ",".join(str(x) for x in range(1, total + 1) if x not in keep)
            hundo = RunUndo(ctx, "Word 拆分（副本删节）")
            ok, detail = word_page_replace(ctx, out, spec, "delete", "", hundo)
            if not ok:
                try:
                    os.remove(out)
                except OSError:
                    pass
                if detail:      # 写入失败时 save_inplace 已报错，避免重复计数
                    ctx.fail(path, "拆分失败: %s" % detail)
                ok_all = False
                break
            undo.created(out)
            parts.append(os.path.basename(out))
        if ok_all and parts:
            done = True
            ctx.ok(path, "拆分为 %d 个文件（按节）: %s%s"
                   % (len(parts), ", ".join(parts[:3]),
                      " 等" if len(parts) > 3 else ""))
    undo.finalize(changed=done)


def _run_word_merge(ctx):
    from docx import Document
    undo = RunUndo(ctx, "Word 合并成单个文件")
    done = False
    for folder, files in _merge_groups(ctx, _WORD_EXTS):
        ctx.check_cancel()
        if len(files) < 2:
            for f in files:
                ctx.skip(f, "该目录下仅 1 个文件，无需合并")
            continue
        try:
            from docxcompose.composer import Composer
            composer = Composer(Document(files[0]))
            for f in files[1:]:
                composer.append(Document(f))
        except Exception as e:
            for f in files:
                ctx.fail(f, "合并失败: %s" % e)
            continue
        out = _merge_out_path(folder, ".docx")
        try:
            composer.save(out)
        except Exception as e:
            for f in files:
                ctx.fail(f, "写入失败: %s" % e)
            continue
        undo.created(out)
        done = True
        _mark_group(ctx, files, out, "已合并 %d 个文件" % len(files))
    undo.finalize(changed=done)


# ════════ PPT 拆分 / 合并 ════════

def _run_ppt_split(ctx):
    if _bad_size(ctx, "slides_per_file", "每文件页数"):
        return
    n = _int_param(ctx, "slides_per_file", 1)
    from pptx import Presentation
    from features.content_ppt import _drop_slides
    undo = RunUndo(ctx, "PPT 拆分成多个文件")
    done = False
    for path in _split_inputs(ctx, _PPT_EXTS):
        ctx.check_cancel()
        try:
            total = len(Presentation(path).slides)
        except Exception as e:
            ctx.fail(path, "读取失败: %s" % e)
            continue
        if total <= n:
            ctx.skip(path, "共 %d 页，不足拆分" % total)
            continue
        parts = []
        try:
            for i, (a, b) in enumerate(_chunks(total, n), 1):
                out = _part_path(path, i)
                shutil.copy2(path, out)
                prs = Presentation(out)
                drop = [k for k in range(total) if not (a <= k + 1 <= b)]
                _drop_slides(prs, drop)
                prs.save(out)
                undo.created(out)
                parts.append(os.path.basename(out))
        except Exception as e:
            ctx.fail(path, "拆分失败: %s" % e)
            continue
        done = True
        ctx.ok(path, "拆分为 %d 个文件: %s%s"
               % (len(parts), ", ".join(parts[:3]),
                  " 等" if len(parts) > 3 else ""))
    undo.finalize(changed=done)


# ── PPT OOXML 包级合并 ──

_NS_P = "http://schemas.openxmlformats.org/presentationml/2006/main"
_NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
_NS_REL = "http://schemas.openxmlformats.org/package/2006/relationships"
_NS_CT = "http://schemas.openxmlformats.org/package/2006/content-types"
_SLIDE_RELTYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide"


def _rels_path(part):
    d, n = posixpath.split(part)
    return posixpath.join(d, "_rels", n + ".rels")


def _rel_target(from_part, to_abs):
    return posixpath.relpath(to_abs, posixpath.dirname(from_part))


def _slide_paths(parts):
    out = []
    for n in parts:
        m = re.match(r"ppt/slides/slide(\d+)\.xml$", n)
        if m:
            out.append((int(m.group(1)), n))
    return [n for _, n in sorted(out)]


def _merge_pptx(base_path, other_paths, out_path):
    """OOXML 包级 PPT 合并：把 other_paths 的每页 slide XML 及其关联 parts
    递归复制进 base 包，追加到 sldIdLst。版式重定向到 base 已有版式，
    备注页不迁移（诚实边界，见模块 docstring）。失败抛异常。
    """
    from lxml import etree

    def _parse(b):
        return etree.fromstring(b)

    def _ser(el):
        return etree.tostring(el, xml_declaration=True, encoding="UTF-8",
                              standalone=True)

    with zipfile.ZipFile(base_path) as z:
        parts = {n: z.read(n) for n in z.namelist()}
    ct = _parse(parts["[Content_Types].xml"])
    pres = _parse(parts["ppt/presentation.xml"])
    prels = _parse(parts["ppt/_rels/presentation.xml.rels"])

    nums = [int(m.group(1)) for n in parts
            for m in [re.match(r"ppt/slides/slide(\d+)\.xml$", n)] if m]
    next_slide = max(nums, default=0) + 1
    sld_ids = [int(e.get("id")) for e in pres.iter("{%s}sldId" % _NS_P)]
    next_sld_id = max(sld_ids, default=255) + 1
    rids = [int(m.group(1)) for e in prels
            for m in [re.match(r"rId(\d+)$", e.get("Id") or "")] if m]
    next_rid = max(rids, default=0) + 1

    layouts = sorted(n for n in parts
                     if re.match(r"ppt/slideLayouts/slideLayout\d+\.xml$", n))
    if not layouts:
        raise RuntimeError("目标文件缺少幻灯片版式（slideLayout），无法合并")
    dest_layout = layouts[0]

    def _ensure_ct(src_part, dest_part, sct):
        """把 src 的内容类型登记进目标 [Content_Types].xml。"""
        ctype = None
        is_override = False
        for e in sct.findall("{%s}Override" % _NS_CT):
            if e.get("PartName") == "/" + src_part:
                ctype, is_override = e.get("ContentType"), True
                break
        if ctype is None:
            ext = src_part.rsplit(".", 1)[-1].lower()
            for e in sct.findall("{%s}Default" % _NS_CT):
                if e.get("Extension", "").lower() == ext:
                    ctype = e.get("ContentType")
                    break
        if ctype is None:
            return
        if is_override:
            have = any(e.get("PartName") == "/" + dest_part
                       for e in ct.findall("{%s}Override" % _NS_CT))
            if not have:
                ov = _etree_sub(ct, "{%s}Override" % _NS_CT)
                ov.set("PartName", "/" + dest_part)
                ov.set("ContentType", ctype)
        else:
            ext = dest_part.rsplit(".", 1)[-1].lower()
            have = any(e.get("Extension", "").lower() == ext
                       for e in ct.findall("{%s}Default" % _NS_CT))
            if not have:
                d = _etree_sub(ct, "{%s}Default" % _NS_CT)
                d.set("Extension", ext)
                d.set("ContentType", ctype)

    def _etree_sub(parent, tag):
        # 子元素挂到父元素命名空间上下文中（lxml 自动复用前缀）
        return etree.SubElement(parent, tag)

    def _unique_dest(abs_src):
        if abs_src not in parts:
            return abs_src
        d, n = posixpath.split(abs_src)
        stem, ext = posixpath.splitext(n)
        i = 2
        while True:
            cand = posixpath.join(d, "%s_%d%s" % (stem, i, ext))
            if cand not in parts:
                return cand
            i += 1

    for src_path in other_paths:
        with zipfile.ZipFile(src_path) as z:
            sparts = {n: z.read(n) for n in z.namelist()}
        sct = _parse(sparts["[Content_Types].xml"])
        mapping = {}
        for src_slide in _slide_paths(sparts):
            dest_slide = "ppt/slides/slide%d.xml" % next_slide
            next_slide += 1
            mapping[src_slide] = dest_slide
            queue = [(src_slide, dest_slide)]
            while queue:
                sp, dp = queue.pop(0)
                parts[dp] = sparts[sp]
                _ensure_ct(sp, dp, sct)
                srels_p = _rels_path(sp)
                drels_p = _rels_path(dp)
                parts.pop(drels_p, None)
                if srels_p not in sparts:
                    continue
                srels = _parse(sparts[srels_p])
                drels = etree.Element("{%s}Relationships" % _NS_REL,
                                      nsmap={None: _NS_REL})
                for rel in srels:
                    rtype = rel.get("Type") or ""
                    target = rel.get("Target") or ""
                    if rtype.endswith("/notesSlide"):
                        continue    # 备注页不迁移（诚实边界）
                    nr = etree.SubElement(drels, "{%s}Relationship" % _NS_REL)
                    nr.set("Id", rel.get("Id"))
                    nr.set("Type", rtype)
                    if rel.get("TargetMode") == "External":
                        nr.set("Target", target)
                        nr.set("TargetMode", "External")
                    elif rtype.endswith("/slideLayout"):
                        nr.set("Target", _rel_target(dp, dest_layout))
                    else:
                        t_abs = posixpath.normpath(
                            posixpath.join(posixpath.dirname(sp), target))
                        if t_abs in mapping:
                            t_dest = mapping[t_abs]
                        else:
                            t_dest = _unique_dest(t_abs)
                            mapping[t_abs] = t_dest
                            queue.append((t_abs, t_dest))
                        nr.set("Target", _rel_target(dp, t_dest))
                parts[drels_p] = _ser(drels)
            # 追加到 sldIdLst + presentation 关系
            rel = etree.SubElement(prels, "{%s}Relationship" % _NS_REL)
            rel.set("Id", "rId%d" % next_rid)
            rel.set("Type", _SLIDE_RELTYPE)
            rel.set("Target", "slides/slide%d.xml" % (next_slide - 1))
            sldlst = pres.find("{%s}sldIdLst" % _NS_P)
            sld = etree.SubElement(sldlst, "{%s}sldId" % _NS_P)
            sld.set("id", str(next_sld_id))
            sld.set("{%s}id" % _NS_R, "rId%d" % next_rid)
            next_rid += 1
            next_sld_id += 1

    parts["ppt/presentation.xml"] = _ser(pres)
    parts["ppt/_rels/presentation.xml.rels"] = _ser(prels)
    parts["[Content_Types].xml"] = _ser(ct)
    with zipfile.ZipFile(out_path, "w", zipfile.ZIP_DEFLATED) as z:
        for n, data in parts.items():
            z.writestr(n, data)


def _run_ppt_merge(ctx):
    undo = RunUndo(ctx, "PPT 合并成单个文件")
    done = False
    for folder, files in _merge_groups(ctx, _PPT_EXTS):
        ctx.check_cancel()
        if len(files) < 2:
            for f in files:
                ctx.skip(f, "该目录下仅 1 个文件，无需合并")
            continue
        out = _merge_out_path(folder, ".pptx")
        try:
            _merge_pptx(files[0], files[1:], out)
        except Exception as e:
            try:
                if os.path.exists(out):
                    os.remove(out)
            except OSError:
                pass
            for f in files:
                ctx.fail(f, "合并失败: %s" % e)
            continue
        undo.created(out)
        done = True
        _mark_group(ctx, files, out, "已合并 %d 个文件" % len(files))
    undo.finalize(changed=done)


# ════════ 图片合并（Pillow 垂直/网格拼合） ════════

def _run_image_merge(ctx):
    layout = ctx.params.get("layout", "vertical")
    cols = _int_param(ctx, "columns", 2)
    if layout == "grid" and cols < 1:
        for p in ctx.paths:
            ctx.fail(p, "参数「网格列数」须为 ≥1 的整数")
        return
    target = ctx.params.get("target", "png")
    ext = {"png": ".png", "jpg": ".jpg", "pdf": ".pdf"}.get(target, ".png")
    from PIL import Image
    undo = RunUndo(ctx, "图片合并成单个文件")
    done = False
    for folder, files in _merge_groups(ctx, _IMAGE_EXTS):
        ctx.check_cancel()
        imgs = []
        for f in files:
            try:
                im = Image.open(f)
                im.load()
                imgs.append((f, im))
            except Exception as e:
                ctx.fail(f, "图片读取失败: %s" % e)
        if len(imgs) < 2:
            for f, _ in imgs:
                ctx.skip(f, "可合并图片不足 2 张，无需合并")
            continue
        try:
            if layout == "grid":
                cell_w = max(im.width for _, im in imgs)
                cell_h = max(im.height for _, im in imgs)
                rows = (len(imgs) + cols - 1) // cols
                canvas = Image.new("RGB", (cell_w * cols, cell_h * rows), "white")
                for k, (_, im) in enumerate(imgs):
                    r, c = divmod(k, cols)
                    if im.mode in ("RGBA", "P", "LA"):
                        im = im.convert("RGBA")
                        canvas.paste(im, (c * cell_w, r * cell_h), im)
                    else:
                        canvas.paste(im.convert("RGB"), (c * cell_w, r * cell_h))
            else:   # vertical：垂直拼接，窄图靠左、画布取最大宽
                w = max(im.width for _, im in imgs)
                h = sum(im.height for _, im in imgs)
                canvas = Image.new("RGB", (w, h), "white")
                y = 0
                for _, im in imgs:
                    if im.mode in ("RGBA", "P", "LA"):
                        im = im.convert("RGBA")
                        canvas.paste(im, (0, y), im)
                    else:
                        canvas.paste(im.convert("RGB"), (0, y))
                    y += im.height
        except Exception as e:
            for f, _ in imgs:
                ctx.fail(f, "拼合失败: %s" % e)
            continue
        finally:
            for _, im in imgs:
                try:
                    im.close()
                except Exception:
                    pass
        out = _merge_out_path(folder, ext)
        try:
            if ext == ".jpg":
                canvas.save(out, "JPEG")
            elif ext == ".pdf":
                canvas.save(out, "PDF", resolution=100)
            else:
                canvas.save(out, "PNG")
        except Exception as e:
            for f, _ in imgs:
                ctx.fail(f, "写入失败: %s" % e)
            continue
        canvas.close()
        undo.created(out)
        done = True
        _mark_group(ctx, [f for f, _ in imgs], out, "已合并 %d 张图片" % len(imgs))
    undo.finalize(changed=done)


# ════════ 注册 13 个功能 ════════

register(Feature(
    id="word_split",
    name="Word 拆分成多个文件",
    category=CATEGORY,
    desc="将 Word 文件按指定节数拆分成多个 Word 文件（docx 按物理页精确拆分无原生"
         "开源方案，以「节/分节符」为拆分单位，如实标注）。",
    input_mode=MODE_FILES,
    accepted_exts=_WORD_EXTS,
    params=[Param("sections_per_file", "每文件节数", PARAM_INT, 1,
                  help="按「节（分节符）」拆分，非物理页")],
    run=_run_word_split,
))

register(Feature(
    id="word_merge",
    name="Word 合并成单个文件",
    category=CATEGORY,
    desc="将所有 Word 文件合并成一个文件（docxcompose 保留样式与编号连续性），"
         "也可以批量将多个文件夹中的文件按每个文件夹单独处理。",
    input_mode=MODE_FILES,
    accepted_exts=_WORD_EXTS,
    params=[],
    run=_run_word_merge,
))

register(Feature(
    id="excel_split",
    name="Excel 拆分成多个文件",
    category=CATEGORY,
    desc="将 Excel 文件按指定 Sheet 数或行数拆分成多个 Excel 文件"
         "（复制值与基础样式，不要求完整格式保真）。",
    input_mode=MODE_FILES,
    accepted_exts=_EXCEL_EXTS,
    params=[
        Param("split_mode", "拆分方式", PARAM_CHOICE, "sheet",
              options=[("sheet", "按 Sheet 数"), ("row", "按行数")]),
        Param("size", "拆分粒度", PARAM_INT, 1,
              help="按 Sheet 数拆 = 每文件 Sheet 数；按行数拆 = 每文件数据行数"),
        Param("keep_header", "首行标题保留到每个文件", PARAM_BOOL, True,
              help="仅按行数拆分时生效；跨块的合并单元格不保留"),
    ],
    run=_run_excel_split,
))

register(Feature(
    id="excel_merge",
    name="Excel 合并成单个文件",
    category=CATEGORY,
    desc="将所有 Excel 文件合并成一个文件（多文件 Sheet 依次追加，重名 Sheet 自动"
         "加后缀；复制值与基础样式），也可以批量将多个文件夹中的文件按每个文件夹单独处理。",
    input_mode=MODE_FILES,
    accepted_exts=_EXCEL_EXTS,
    params=[],
    run=_run_excel_merge,
))

register(Feature(
    id="csv_split",
    name="CSV 拆分成多个文件",
    category=CATEGORY,
    desc="将 CSV 文件按指定行数拆分成多个文件（可保留表头到每个文件）。",
    input_mode=MODE_FILES,
    accepted_exts=_CSV_EXTS,
    params=[
        Param("lines_per_file", "每文件行数（数据行）", PARAM_INT, 100),
        Param("keep_header", "首行表头保留到每个文件", PARAM_BOOL, True),
        Param("encoding", "编码", PARAM_CHOICE, "auto",
              options=TEXT_ENCODINGS, help="自动 = chardet 探测"),
    ],
    run=_run_csv_split,
))

register(Feature(
    id="csv_merge",
    name="CSV 合并成单个文件",
    category=CATEGORY,
    desc="将所有 CSV 文件合并成一个文件（可选表头去重：首个文件保留表头，"
         "其余跳过首行），也可以批量将多个文件夹中的文件按每个文件夹单独处理。",
    input_mode=MODE_FILES,
    accepted_exts=_CSV_EXTS,
    params=[
        Param("dedupe_header", "表头去重", PARAM_BOOL, True,
              help="开启时跳过后续文件的首行"),
        Param("encoding", "编码", PARAM_CHOICE, "auto",
              options=TEXT_ENCODINGS, help="自动 = chardet 探测；输出采用首个文件的编码"),
    ],
    run=_run_csv_merge,
))

register(Feature(
    id="ppt_split",
    name="PPT 拆分成多个文件",
    category=CATEGORY,
    desc="将 PPT 文件按指定页数拆分成多个 PPT 文件。",
    input_mode=MODE_FILES,
    accepted_exts=_PPT_EXTS,
    params=[Param("slides_per_file", "每文件页数", PARAM_INT, 1)],
    run=_run_ppt_split,
))

register(Feature(
    id="ppt_merge",
    name="PPT 合并成单个文件",
    category=CATEGORY,
    desc="将所有 PPT 文件合并成一个文件（OOXML 包级逐页复制，保留图片/图表等内容；"
         "版式随目标文件主题，备注页不迁移），也可以批量将多个文件夹中的文件"
         "按每个文件夹单独处理。",
    input_mode=MODE_FILES,
    accepted_exts=_PPT_EXTS,
    params=[],
    run=_run_ppt_merge,
))

register(Feature(
    id="pdf_split",
    name="PDF 拆分成多个文件",
    category=CATEGORY,
    desc="批量将 PDF 文件按指定页数拆分成多个 PDF 文件。",
    input_mode=MODE_FILES,
    accepted_exts=_PDF_EXTS,
    params=[Param("pages_per_file", "每文件页数", PARAM_INT, 1)],
    run=_run_pdf_split,
))

register(Feature(
    id="pdf_merge",
    name="PDF 合并成单个文件",
    category=CATEGORY,
    desc="将所有 PDF 文件合并成一个文件，也可以批量将多个文件夹中的文件"
         "按每个文件夹单独处理。",
    input_mode=MODE_FILES,
    accepted_exts=_PDF_EXTS,
    params=[],
    run=_run_pdf_merge,
))

register(Feature(
    id="text_split",
    name="文本拆分成多个文件",
    category=CATEGORY,
    desc="将文本文件按指定行数拆分成多个文本文件。",
    input_mode=MODE_FILES,
    accepted_exts=_TEXT_EXTS,
    params=[
        Param("lines_per_file", "每文件行数", PARAM_INT, 100),
        Param("encoding", "编码", PARAM_CHOICE, "auto",
              options=TEXT_ENCODINGS, help="自动 = chardet 探测后按原编码写出"),
    ],
    run=_run_text_split,
))

register(Feature(
    id="text_merge",
    name="文本合并成单个文件",
    category=CATEGORY,
    desc="将所有文本文件合并成一个文件，也可以批量将多个文件夹中的文件"
         "按每个文件夹单独处理。",
    input_mode=MODE_FILES,
    accepted_exts=_TEXT_EXTS,
    params=[Param("encoding", "编码", PARAM_CHOICE, "auto",
                  options=TEXT_ENCODINGS,
                  help="自动 = chardet 探测；输出采用首个文件的编码")],
    run=_run_text_merge,
))

register(Feature(
    id="image_merge",
    name="图片合并成单个文件",
    category=CATEGORY,
    desc="将所有图片合并成一个文件（垂直或网格拼合，输出 png/jpg/pdf），"
         "也可以批量将多个文件夹中的文件按每个文件夹单独处理。",
    input_mode=MODE_FILES,
    accepted_exts=_IMAGE_EXTS,
    params=[
        Param("layout", "拼合方式", PARAM_CHOICE, "vertical",
              options=[("vertical", "垂直拼接"), ("grid", "网格拼合")]),
        Param("columns", "网格列数", PARAM_INT, 2, help="仅网格拼合时生效"),
        Param("target", "输出格式", PARAM_CHOICE, "png",
              options=[("png", "PNG"), ("jpg", "JPG"), ("pdf", "PDF")]),
    ],
    run=_run_image_merge,
))
