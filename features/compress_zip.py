"""B6「压缩解压」族 —— 7 个功能（对标 wodeabc /COMPRESS_TAB）。

- word/excel/ppt_compress：OOXML 重打包优化 —— 全部条目 deflate level 9 重压缩 +
  media 位图（JPEG 重编码/PNG optimize）重压缩；压缩无收益保留原文件并如实说明。
- pdf_compress：pymupdf save(garbage=4, deflate) + 可选图片 JPEG 重编码降质。
- file_compress / folder_compress：zip（zipfile）/ 7z（py7zr）逐文件/逐文件夹出包。
- file_uncompress：zip / 7z 解压到各自独立文件夹；zip 非 UTF-8 标志的文件名按
  GBK 兜底解码（中文压缩包常见），并防路径穿越。

诚实边界：只处理 OOXML（.docx/.xlsx/.pptx），旧二进制 .doc/.xls/.ppt 跳过；
媒体重压缩只处理静态位图（SVG/EMF/动图原样保留）。
"""

import io
import os
import posixpath
import zipfile

from features.registry import (
    Feature, Param, register,
    MODE_FILES, MODE_FOLDERS,
    PARAM_INT, PARAM_BOOL, PARAM_CHOICE,
    collect_files,
)
from features.content_common import RunUndo

CATEGORY = "压缩解压"

DOCX_EXTS = [".docx"]
XLSX_EXTS = [".xlsx"]
PPTX_EXTS = [".pptx"]
OOXML_EXTS = DOCX_EXTS + XLSX_EXTS + PPTX_EXTS
PDF_EXTS = [".pdf"]
ZIP_FORMATS = [("zip", "ZIP"), ("7z", "7Z")]

_RASTER_MEDIA_EXTS = (".png", ".jpg", ".jpeg", ".bmp", ".tif", ".tiff", ".gif")


# ════════ 通用辅助 ════════

def _int_param(ctx, key, default=0):
    raw = ctx.params.get(key, default)
    try:
        return int(str(raw).strip())
    except (TypeError, ValueError):
        return default


def _bool_param(ctx, key, default=True):
    v = ctx.params.get(key, default)
    if isinstance(v, str):
        return v.strip().lower() in ("true", "1", "yes", "是")
    return bool(v)


def _human(nbytes):
    if nbytes >= 1048576:
        return "%.2f MB" % (nbytes / 1048576.0)
    if nbytes >= 1024:
        return "%.1f KB" % (nbytes / 1024.0)
    return "%d B" % nbytes


def _split_inputs(ctx, exts):
    allowed = {e.lower() for e in exts} if exts else None  # 空 = 不限类型
    out = []
    for p in ctx.paths:
        if os.path.isfile(p):
            if allowed is not None and os.path.splitext(p)[1].lower() not in allowed:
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


def _unique_path(path):
    stem, ext = os.path.splitext(path)
    n = 1
    while os.path.exists(path):
        path = "%s(%d)%s" % (stem, n, ext)
        n += 1
    return path


# ════════ OOXML 重打包（Word/Excel/PPT 优化压缩共用） ════════

def _recompress_media(data, name, quality):
    """OOXML media 位图重压缩；非位图/动图/失败一律原样返回（无损保护）。"""
    if not name.lower().endswith(_RASTER_MEDIA_EXTS):
        return data
    from PIL import Image
    try:
        im = Image.open(io.BytesIO(data))
        if getattr(im, "is_animated", False):
            return data
        fmt = (im.format or "PNG").upper()
        buf = io.BytesIO()
        if fmt in ("JPEG", "MPO"):
            im.save(buf, "JPEG", quality=quality, optimize=True)
        elif fmt in ("PNG", "BMP", "GIF", "TIFF"):
            im.save(buf, fmt, optimize=True)
        else:
            return data
        new = buf.getvalue()
        return new if len(new) < len(data) else data
    except Exception:
        return data


def _repack_ooxml(ctx, undo, path, img_quality):
    """OOXML 全条目 deflate level 9 重压缩 + media 位图重压缩，无收益不写回。"""
    old_size = os.path.getsize(path)
    try:
        with zipfile.ZipFile(path) as zin:
            infos = zin.infolist()
            if zin.testzip() is not None:
                raise ValueError("ZIP 结构校验失败")
            payload = []
            for info in infos:
                data = zin.read(info.filename)
                low = info.filename.lower()
                if "/media/" in low or low.startswith(("word/media/", "xl/media/", "ppt/media/")):
                    data = _recompress_media(data, info.filename, img_quality)
                payload.append((info, data))
    except Exception as e:
        ctx.fail(path, "读取失败: %s" % e)
        return False
    tmp = path + ".__efe_tmp__"
    try:
        undo.backup(path)
        with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED, compresslevel=9) as zout:
            for info, data in payload:  # 保持原条目顺序（[Content_Types].xml 居首）
                zi = zipfile.ZipInfo(info.filename, date_time=info.date_time)
                zi.compress_type = zipfile.ZIP_DEFLATED
                zi.external_attr = info.external_attr
                zout.writestr(zi, data)
        new_size = os.path.getsize(tmp)
        if new_size >= old_size:
            os.remove(tmp)
            ctx.ok(path, "已是最优体积（原 %s ≥ 重压缩后 %s），保留原文件"
                   % (_human(old_size), _human(new_size)))
            return True
        os.replace(tmp, path)
        ctx.ok(path, "%s → %s（图片画质 %d）"
               % (_human(old_size), _human(new_size), img_quality))
        return True
    except Exception as e:
        try:
            if os.path.exists(tmp):
                os.remove(tmp)
        except OSError:
            pass
        ctx.fail(path, "写入失败: %s" % e)
        return False


def _run_office_compress(ctx, exts):
    quality = _int_param(ctx, "img_quality", 70)
    if not 1 <= quality <= 95:
        for p in ctx.paths:
            ctx.fail(p, "参数「图片画质」须为 1-95 的整数")
        return
    undo = RunUndo(ctx, "Office 优化与压缩")
    for path in _split_inputs(ctx, exts):
        ctx.check_cancel()
        _repack_ooxml(ctx, undo, path, quality)
    undo.finalize()


def _run_word_compress(ctx):
    _run_office_compress(ctx, DOCX_EXTS)


def _run_excel_compress(ctx):
    _run_office_compress(ctx, XLSX_EXTS)


def _run_ppt_compress(ctx):
    _run_office_compress(ctx, PPTX_EXTS)


# ════════ PDF 优化压缩（pymupdf） ════════

def _pdf_recompress_images(doc, quality):
    """全文档位图 JPEG 重编码；返回替换的图片数。"""
    from PIL import Image
    replaced = 0
    seen = set()
    for page in doc:
        for img in page.get_images(full=True):
            xref = img[0]
            if xref in seen:
                continue
            seen.add(xref)
            try:
                info = doc.extract_image(xref)
            except Exception:
                continue
            ext = (info.get("ext") or "").lower()
            if ext not in ("jpg", "jpeg", "png"):
                continue
            try:
                im = Image.open(io.BytesIO(info["image"]))
                if getattr(im, "is_animated", False):
                    continue
                if im.mode in ("RGBA", "LA", "P", "PA"):
                    im = im.convert("RGB")
                buf = io.BytesIO()
                im.save(buf, "JPEG", quality=quality, optimize=True)
                new = buf.getvalue()
                if len(new) >= len(info["image"]):
                    continue
                page.replace_image(xref, stream=new)
                replaced += 1
            except Exception:
                continue
    return replaced


def _run_pdf_compress(ctx):
    quality = _int_param(ctx, "img_quality", 70)
    if not 1 <= quality <= 95:
        for p in ctx.paths:
            ctx.fail(p, "参数「图片画质」须为 1-95 的整数")
        return
    import pymupdf
    undo = RunUndo(ctx, "PDF 优化与压缩")
    for path in _split_inputs(ctx, PDF_EXTS):
        ctx.check_cancel()
        doc = None
        try:
            doc = pymupdf.open(path)
            if doc.needs_pass:
                doc.close()
                ctx.skip(path, "PDF 已加密，无法优化压缩")
                continue
            replaced = 0
            if _bool_param(ctx, "recompress_images", True):
                replaced = _pdf_recompress_images(doc, quality)
            old_size = os.path.getsize(path)
            tmp = path + ".__efe_tmp__"
            undo.backup(path)
            doc.save(tmp, garbage=4, deflate=True, deflate_images=True,
                     deflate_fonts=True, clean=True)
            doc.close()
            doc = None
            new_size = os.path.getsize(tmp)
            if new_size >= old_size:
                os.remove(tmp)
                ctx.ok(path, "已是最优体积（原 %s ≥ 优化后 %s），保留原文件"
                       % (_human(old_size), _human(new_size)))
                continue
            os.replace(tmp, path)
            note = "，重编码图片 %d 张" % replaced if replaced else ""
            ctx.ok(path, "%s → %s（garbage=4 + deflate%s）"
                   % (_human(old_size), _human(new_size), note))
        except Exception as e:
            if doc is not None:
                try:
                    doc.close()
                except Exception:
                    pass
            ctx.fail(path, "压缩失败: %s" % e)
    undo.finalize()


# ════════ 文件/文件夹转压缩包 ════════

def _make_archive(ctx, undo, out_path, fmt, sources):
    """sources: [(abs_path, arcname)]。返回 (out_path, 原始字节总量) 或 None。"""
    total = 0
    try:
        if fmt == "zip":
            with zipfile.ZipFile(out_path, "w", zipfile.ZIP_DEFLATED,
                                 compresslevel=9) as z:
                for p, arc in sources:
                    z.write(p, arc)
                    total += os.path.getsize(p)
        else:
            import py7zr
            with py7zr.SevenZipFile(out_path, "w") as z:
                for p, arc in sources:
                    z.write(p, arcname=arc)
                    total += os.path.getsize(p)
    except Exception as e:
        try:
            if os.path.exists(out_path):
                os.remove(out_path)
        except OSError:
            pass
        return None, str(e)
    undo.created(out_path)
    return out_path, None


def _run_file_compress(ctx):
    fmt = str(ctx.params.get("format", "zip") or "zip").lower()
    if fmt not in ("zip", "7z"):
        for p in ctx.paths:
            ctx.fail(p, "参数「压缩包格式」无效")
        return
    undo = RunUndo(ctx, "文件转成压缩包")
    for path in _split_inputs(ctx, []):
        ctx.check_cancel()
        stem, _ext = os.path.splitext(path)
        out = _unique_path(stem + "." + fmt)
        result, err = _make_archive(ctx, undo, out, fmt, [(path, os.path.basename(path))])
        if err:
            ctx.fail(path, "压缩失败: %s" % err)
            continue
        ctx.ok(path, "→ %s（%s）" % (os.path.basename(result), _human(os.path.getsize(result))))
    undo.finalize()


def _run_folder_compress(ctx):
    fmt = str(ctx.params.get("format", "zip") or "zip").lower()
    if fmt not in ("zip", "7z"):
        for p in ctx.paths:
            ctx.fail(p, "参数「压缩包格式」无效")
        return
    undo = RunUndo(ctx, "文件夹转成压缩包")
    for path in ctx.paths:
        ctx.check_cancel()
        if not os.path.isdir(path):
            ctx.skip(path, "不是文件夹（文件夹转压缩包仅接受文件夹）")
            continue
        parent = os.path.dirname(path) or "."
        out = _unique_path(os.path.join(parent, os.path.basename(path) + "." + fmt))
        name = os.path.basename(path)
        sources = []
        for root, _dirs, names in os.walk(path):
            for n in sorted(names):
                p = os.path.join(root, n)
                arc = os.path.join(name, os.path.relpath(p, path))
                sources.append((p, arc))
        if not sources:
            ctx.skip(path, "文件夹为空")
            continue
        result, err = _make_archive(ctx, undo, out, fmt, sources)
        if err:
            ctx.fail(path, "压缩失败: %s" % err)
            continue
        ctx.ok(path, "→ %s（%d 个文件，%s）"
               % (os.path.basename(result), len(sources), _human(os.path.getsize(result))))
    undo.finalize()


# ════════ 压缩包解压 ════════

def _fix_zip_name(info):
    """zip 无 UTF-8 标志时文件名按 cp437→GBK 兜底解码（中文 Windows 压缩包常见）。"""
    name = info.filename
    if not (info.flag_bits & 0x800) and isinstance(name, str):
        try:
            fixed = name.encode("cp437").decode("gbk")
            if fixed:
                return fixed
        except (UnicodeEncodeError, UnicodeDecodeError):
            pass
    return name


def _safe_join(dest, arcname):
    """解压目标路径防穿越：拒绝绝对路径/盘符/..，返回规范路径或 None。"""
    name = arcname.replace("\\", "/")
    name = posixpath.normpath(name)
    if name.startswith(("/", "..")) or (len(name) > 1 and name[1] == ":"):
        return None
    if any(part == ".." for part in name.split("/")):
        return None
    return os.path.join(dest, *name.split("/"))


def _unzip_to(path, dest):
    extracted = []
    with zipfile.ZipFile(path) as zf:
        for info in zf.infolist():
            name = _fix_zip_name(info)
            if info.is_dir():
                continue
            target = _safe_join(dest, name)
            if target is None:
                raise ValueError("压缩包含不安全路径: %s" % info.filename)
            os.makedirs(os.path.dirname(target), exist_ok=True)
            with zf.open(info) as src, open(target, "wb") as out:
                out.write(src.read())
            extracted.append(target)
    return extracted


def _unzip7z_to(path, dest):
    import py7zr
    with py7zr.SevenZipFile(path, "r") as z:
        z.extractall(dest)
    files = []
    for _root, _dirs, names in os.walk(dest):
        files.extend(names)
    return files


def _run_file_uncompress(ctx):
    undo = RunUndo(ctx, "压缩包文件解压")
    for path in ctx.paths:
        ctx.check_cancel()
        if not os.path.isfile(path):
            ctx.skip(path, "路径不存在或不是文件")
            continue
        ext = os.path.splitext(path)[1].lower()
        if ext not in (".zip", ".7z"):
            ctx.skip(path, "不支持的文件类型（仅支持 zip / 7z）")
            continue
        dest = _unique_path(os.path.join(os.path.dirname(path) or ".",
                                         os.path.splitext(os.path.basename(path))[0]
                                         + "_解压"))
        try:
            os.makedirs(dest)
        except OSError as e:
            ctx.fail(path, "创建目标文件夹失败: %s" % e)
            continue
        try:
            if ext == ".zip":
                files = _unzip_to(path, dest)
            else:
                files = _unzip7z_to(path, dest)
        except Exception as e:
            ctx.fail(path, "解压失败: %s" % e)
            continue
        undo.created(dest)
        ctx.ok(path, "解压到 %s（%d 个文件）" % (os.path.basename(dest), len(files)))
    undo.finalize()


# ════════ 注册 ════════

register(Feature(
    id="word_compress",
    name="Word 优化与压缩",
    category=CATEGORY,
    desc="自动压缩 Word 文件体积：全部内容 deflate 最高级重压缩 + 内嵌图片重压缩"
         "（JPEG 重编码 / PNG 无损优化）；无收益时保留原文件。仅支持 .docx。",
    input_mode=MODE_FILES,
    accepted_exts=DOCX_EXTS,
    params=[Param("img_quality", "图片画质 (1-95)", PARAM_INT, 70)],
    run=_run_word_compress,
))

register(Feature(
    id="excel_compress",
    name="Excel 优化与压缩",
    category=CATEGORY,
    desc="自动压缩 Excel 文件体积：全部内容 deflate 最高级重压缩 + 内嵌图片重压缩；"
         "无收益时保留原文件。仅支持 .xlsx。",
    input_mode=MODE_FILES,
    accepted_exts=XLSX_EXTS,
    params=[Param("img_quality", "图片画质 (1-95)", PARAM_INT, 70)],
    run=_run_excel_compress,
))

register(Feature(
    id="ppt_compress",
    name="PPT 优化与压缩",
    category=CATEGORY,
    desc="自动压缩 PPT 文件体积：全部内容 deflate 最高级重压缩 + 内嵌图片重压缩；"
         "无收益时保留原文件。仅支持 .pptx。",
    input_mode=MODE_FILES,
    accepted_exts=PPTX_EXTS,
    params=[Param("img_quality", "图片画质 (1-95)", PARAM_INT, 70)],
    run=_run_ppt_compress,
))

register(Feature(
    id="pdf_compress",
    name="PDF 优化与压缩",
    category=CATEGORY,
    desc="自动压缩 PDF 文件体积：pymupdf garbage 清理无效对象 + deflate 重压缩，"
         "可选内嵌图片 JPEG 重编码降质；加密 PDF 跳过。",
    input_mode=MODE_FILES,
    accepted_exts=PDF_EXTS,
    params=[
        Param("img_quality", "图片画质 (1-95)", PARAM_INT, 70),
        Param("recompress_images", "重编码内嵌图片降质", PARAM_BOOL, True,
              help="关闭后仅做结构优化（garbage/deflate），图片原样保留"),
    ],
    run=_run_pdf_compress,
))

register(Feature(
    id="file_compress",
    name="文件转成压缩包",
    category=CATEGORY,
    desc="将每个文件转成单独的压缩包文件（ZIP / 7Z 可选），包名与原文件同名。",
    input_mode=MODE_FILES,
    accepted_exts=[],
    params=[Param("format", "压缩包格式", PARAM_CHOICE, "zip", options=ZIP_FORMATS)],
    run=_run_file_compress,
))

register(Feature(
    id="folder_compress",
    name="文件夹转成压缩包",
    category=CATEGORY,
    desc="将每个文件夹转成单独的压缩包文件（ZIP / 7Z 可选），包内保留文件夹本身，"
         "递归包含全部内容。",
    input_mode=MODE_FOLDERS,
    accepted_exts=[],
    params=[Param("format", "压缩包格式", PARAM_CHOICE, "zip", options=ZIP_FORMATS)],
    run=_run_folder_compress,
))

register(Feature(
    id="file_uncompress",
    name="压缩包文件解压",
    category=CATEGORY,
    desc="将每个压缩包文件解压到单独的文件夹中（支持 ZIP / 7Z）；ZIP 中文文件名按 "
         "GBK 兜底解码，含路径穿越（../）条目的压缩包会被拒绝。",
    input_mode=MODE_FILES,
    accepted_exts=[".zip", ".7z"],
    params=[],
    run=_run_file_uncompress,
))
