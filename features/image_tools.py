"""B6「图片处理」族 —— 3 个功能（对标 wodeabc /IMAGE_TAB）。

- image_compress：图片压缩 —— 按画质（JPEG/WebP quality）+ 可选最长边缩放；
  PNG/BMP 走 optimize 重存；压缩无收益（新体积 ≥ 原体积）时保留原文件并如实说明。
- image_edit：旋转 / 裁剪 / 翻转（Pillow，参数化，顺序 裁剪→旋转→翻转）。
- image_color_convert：RGB / CMYK / 灰度(L) 转换；CMYK 仅 JPEG 支持，
  非 JPEG 输出转存为同名 .jpg（新建文件，撤销=删除）。

诚实边界：动态图（GIF/WebP 多帧）重存会丢帧，一律跳过并如实说明。
"""

import io
import os

from features.registry import (
    Feature, Param, register,
    MODE_FILES,
    PARAM_INT, PARAM_BOOL, PARAM_CHOICE, PARAM_TEXT,
)
from features.content_common import RunUndo

CATEGORY = "图片处理"

IMAGE_EXTS = [".jpg", ".jpeg", ".png", ".bmp", ".gif", ".webp", ".tif", ".tiff"]

_FLIP_CHOICES = [
    ("none", "不翻转"),
    ("horizontal", "水平翻转"),
    ("vertical", "垂直翻转"),
    ("both", "水平+垂直"),
]


# ════════ 共用辅助 ════════

def _int_param(ctx, key, default=0):
    raw = ctx.params.get(key, default)
    try:
        return int(str(raw).strip())
    except (TypeError, ValueError):
        return default


def _split_image_inputs(ctx):
    """文件/文件夹 → 图片文件列表，扩展名守卫（不匹配 skip）。"""
    from features.registry import collect_files
    allowed = {e.lower() for e in IMAGE_EXTS}
    out = []
    for p in ctx.paths:
        if os.path.isfile(p):
            if os.path.splitext(p)[1].lower() not in allowed:
                ctx.skip(p, "不支持的文件类型（仅支持 %s）" % ", ".join(IMAGE_EXTS))
                continue
            out.append(p)
        elif os.path.isdir(p):
            files = collect_files([p])
            for f in files:
                if os.path.splitext(f)[1].lower() in allowed:
                    out.append(f)
                else:
                    ctx.skip(f, "不支持的文件类型")
        else:
            ctx.skip(p, "路径不存在")
    return out


def _open_static_image(path):
    """打开图片；动态图/损坏文件抛 ValueError（调用方报错）。返回 (im, fmt)。"""
    from PIL import Image
    im = Image.open(path)
    if getattr(im, "is_animated", False):
        im.close()
        raise ValueError("动态图（多帧）不支持重存（会丢帧）")
    fmt = (im.format or "PNG").upper()
    return im, fmt


def _encode_image(im, fmt, quality):
    """按原格式编码到字节；返回 bytes。JPEG/WebP 用 quality，PNG/BMP 用 optimize。"""
    buf = io.BytesIO()
    if fmt in ("JPEG", "MPO"):
        im.save(buf, "JPEG", quality=quality, optimize=True)
    elif fmt == "WEBP":
        im.save(buf, "WEBP", quality=quality)
    else:
        im.save(buf, fmt, optimize=True)
    return buf.getvalue()


# ════════ 图片压缩 ════════

def _run_image_compress(ctx):
    quality = _int_param(ctx, "quality", 80)
    if not 1 <= quality <= 95:
        for p in ctx.paths:
            ctx.fail(p, "参数「画质」须为 1-95 的整数")
        return
    max_side = _int_param(ctx, "max_side", 0)
    from PIL import Image, ImageOps
    for path in _split_image_inputs(ctx):
        ctx.check_cancel()
        try:
            old_size = os.path.getsize(path)
            im, fmt = _open_static_image(path)
        except ValueError as e:  # 动态图等明确不适用 → 跳过
            ctx.skip(path, str(e) if str(e) else "读取失败: %s" % e)
            continue
        except Exception as e:
            ctx.fail(path, "读取失败: %s" % e)
            continue
        try:
            # JPEG 按 EXIF 方向先摆正再压缩（EXIF 不回写，方向烘焙进像素）
            if fmt in ("JPEG", "MPO"):
                im = ImageOps.exif_transpose(im)
            if max_side and max(im.size) > max_side:
                ratio = max_side / float(max(im.size))
                im = im.resize((max(1, int(im.width * ratio)),
                                max(1, int(im.height * ratio))),
                               Image.LANCZOS)
            new = _encode_image(im, fmt, quality)
        except Exception as e:
            im.close()
            ctx.fail(path, "压缩失败: %s" % e)
            continue
        im.close()
        if len(new) >= old_size:
            ctx.ok(path, "已是最优体积（原 %d B ≥ 压缩后 %d B），保留原文件"
                   % (old_size, len(new)))
            continue
        undo = RunUndoOnce(ctx, "图片压缩")
        if _write_bytes_inplace(ctx, undo, path, new):
            ctx.ok(path, "%d B → %d B（画质 %d）" % (old_size, len(new), quality))
        undo.finalize()


def _write_bytes_inplace(ctx, undo, path, data):
    """字节就地写回（先备份进撤销账本，临时文件原子替换）。"""
    tmp = path + ".__efe_tmp__"
    try:
        undo.backup(path)
        with open(tmp, "wb") as f:
            f.write(data)
        os.replace(tmp, path)
        return True
    except Exception as e:
        try:
            if os.path.exists(tmp):
                os.remove(tmp)
        except OSError:
            pass
        ctx.fail(path, "写入失败: %s" % e)
        return False


class RunUndoOnce(object):
    """单文件就地修改的撤销账本（RunUndo 的单文件薄封装，便于逐文件 finalize）。"""

    def __init__(self, ctx, desc):
        self._inner = RunUndo(ctx, desc)

    def backup(self, path):
        self._inner.backup(path)

    def finalize(self):
        self._inner.finalize(changed=True)


# ════════ 图片编辑（旋转 / 裁剪 / 翻转） ════════

def _parse_crop(spec):
    """解析 "left,top,right,bottom" 像素裁剪框。空 = 不裁剪；无效返回 None。"""
    spec = str(spec or "").strip()
    if not spec:
        return ()
    parts = [s.strip() for s in spec.split(",")]
    if len(parts) != 4:
        return None
    try:
        vals = [int(s) for s in parts]
    except ValueError:
        return None
    if any(v < 0 for v in vals) or vals[2] <= vals[0] or vals[3] <= vals[1]:
        return None
    return tuple(vals)


def _run_image_edit(ctx):
    rotate = _int_param(ctx, "rotate", 0)
    flip = str(ctx.params.get("flip", "none") or "none")
    crop = _parse_crop(ctx.params.get("crop", ""))
    if crop is None:
        for p in ctx.paths:
            ctx.fail(p, "参数「裁剪」格式无效，应为 像素 left,top,right,bottom")
        return
    if rotate % 360 == 0 and flip == "none" and crop == ():
        for p in ctx.paths:
            ctx.skip(p, "未指定任何编辑操作（旋转/翻转/裁剪均为空）")
        return
    from PIL import Image
    undo = RunUndo(ctx, "图片编辑")
    for path in _split_image_inputs(ctx):
        ctx.check_cancel()
        try:
            im, fmt = _open_static_image(path)
        except ValueError as e:  # 动态图等明确不适用 → 跳过
            ctx.skip(path, str(e) if str(e) else "读取失败: %s" % e)
            continue
        except Exception as e:
            ctx.fail(path, "读取失败: %s" % e)
            continue
        try:
            if crop:
                if crop[2] > im.width or crop[3] > im.height:
                    raise ValueError("裁剪框 %s 超出图片尺寸 %dx%d"
                                     % (str(crop), im.width, im.height))
                im = im.crop(crop)
            if rotate % 360 != 0:
                if im.mode == "P":
                    im = im.convert("RGBA")
                im = im.rotate(rotate % 360, expand=True)
            if flip in ("horizontal", "both"):
                im = im.transpose(Image.FLIP_LEFT_RIGHT)
            if flip in ("vertical", "both"):
                im = im.transpose(Image.FLIP_TOP_BOTTOM)
            new = _encode_image(im, fmt, 90)
        except Exception as e:
            im.close()
            ctx.fail(path, str(e) if str(e) else "编辑失败: %s" % e)
            continue
        im.close()
        if _write_bytes_inplace(ctx, undo, path, new):
            ops = []
            if crop:
                ops.append("裁剪")
            if rotate % 360 != 0:
                ops.append("旋转 %d°" % (rotate % 360))
            if flip != "none":
                ops.append("翻转")
            ctx.ok(path, "%s 完成" % "+".join(ops))
    undo.finalize()


# ════════ 颜色模型转换 ════════

_MODE_MAP = [
    ("rgb", "RGB", "RGB"),
    ("cmyk", "CMYK", "CMYK"),
    ("gray", "GRAY", "L"),
]


def _run_image_color_convert(ctx):
    target_key = str(ctx.params.get("target", "rgb") or "rgb").lower()
    target = next((m for m in _MODE_MAP if m[0] == target_key), None)
    if target is None:
        for p in ctx.paths:
            ctx.fail(p, "参数「目标颜色模型」无效")
        return
    _, target_label, pil_mode = target
    from PIL import Image
    for path in _split_image_inputs(ctx):
        ctx.check_cancel()
        try:
            im, fmt = _open_static_image(path)
        except ValueError as e:  # 动态图等明确不适用 → 跳过
            ctx.skip(path, str(e) if str(e) else "读取失败: %s" % e)
            continue
        except Exception as e:
            ctx.fail(path, "读取失败: %s" % e)
            continue
        if im.mode == pil_mode:
            im.close()
            ctx.skip(path, "已是 %s，无需转换" % target_label)
            continue
        try:
            if pil_mode == "CMYK":
                # RGBA/LA/P 先落 RGB 再转 CMYK（Pillow 不支持带透明通道直转）
                if im.mode in ("RGBA", "LA", "P", "PA"):
                    im = im.convert("RGB").convert("CMYK")
                else:
                    im = im.convert("CMYK")
                new = _encode_image(im, "JPEG", 92)
            else:
                im = im.convert(pil_mode)
                new = _encode_image(im, fmt, 92)
        except Exception as e:
            im.close()
            ctx.fail(path, "转换失败: %s" % e)
            continue
        im.close()
        if pil_mode == "CMYK" and fmt not in ("JPEG", "MPO"):
            # CMYK 仅 JPEG 支持：转存为同名 .jpg 新文件
            stem, _ext = os.path.splitext(path)
            out = stem + ".jpg"
            n = 1
            while os.path.exists(out) and out != path:
                out = "%s(%d).jpg" % (stem, n)
                n += 1
            undo = RunUndo(ctx, "图片颜色模型转换")
            try:
                with open(out, "wb") as f:
                    f.write(new)
            except Exception as e:
                ctx.fail(path, "写入失败: %s" % e)
                continue
            undo.created(out)
            undo.finalize()
            ctx.ok(path, "%s → 新文件 %s（CMYK 仅 JPEG 支持保存）"
                   % (target_label, os.path.basename(out)))
        else:
            undo = RunUndo(ctx, "图片颜色模型转换")
            if _write_bytes_inplace(ctx, undo, path, new):
                ctx.ok(path, "已转换为 %s" % target_label)
            undo.finalize()


# ════════ 注册 ════════

register(Feature(
    id="image_compress",
    name="图片压缩（调整宽高和画质）",
    category=CATEGORY,
    desc="将图片按指定画质批量压缩，可同时限制最长边等比缩小，从而减小图片体积；"
         "压缩无收益时保留原文件并如实说明。动态图（GIF 多帧）跳过。",
    input_mode=MODE_FILES,
    accepted_exts=IMAGE_EXTS,
    params=[
        Param("quality", "画质 (1-95)", PARAM_INT, 80,
              help="JPEG/WebP 有效；PNG/BMP 走无损优化重存"),
        Param("max_side", "最长边上限（像素，0=不缩放）", PARAM_INT, 0),
    ],
    run=_run_image_compress,
))

register(Feature(
    id="image_edit",
    name="图片编辑（旋转/裁剪/翻转）",
    category=CATEGORY,
    desc="批量编辑图片：旋转、按像素裁剪、水平/垂直翻转（处理顺序：裁剪→旋转→翻转）。",
    input_mode=MODE_FILES,
    accepted_exts=IMAGE_EXTS,
    params=[
        Param("rotate", "旋转角度（度，0=不旋转）", PARAM_INT, 0,
              help="顺时针任意角度，如 90 / 180 / -45"),
        Param("crop", "裁剪（像素 left,top,right,bottom，空=不裁剪）", PARAM_TEXT, ""),
        Param("flip", "翻转", PARAM_CHOICE, "none", options=_FLIP_CHOICES),
    ],
    run=_run_image_edit,
))

register(Feature(
    id="image_color_convert",
    name="图片颜色模型转换",
    category=CATEGORY,
    desc="批量转换图片的颜色模型：RGB、CMYK、灰度；CMYK 仅 JPEG 格式支持保存，"
         "其他格式会转存为同名 .jpg 新文件。",
    input_mode=MODE_FILES,
    accepted_exts=IMAGE_EXTS,
    params=[
        Param("target", "目标颜色模型", PARAM_CHOICE, "rgb",
              options=[("rgb", "RGB"), ("cmyk", "CMYK"), ("gray", "灰度")]),
    ],
    run=_run_image_color_convert,
))
