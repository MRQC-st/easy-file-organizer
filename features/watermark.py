"""B6「文件水印」族 —— 9 个功能（对标 wodeabc /WATER_MARK_TAB）。

- image_watermark：图片加水印（Pillow，文字/图片水印，平铺或单枚居中，可旋转调透明度）。
- pdf_watermark：PDF 加水印（Pillow 渲染全页透明水印层 → pymupdf insert_image 叠加）。
- pdf_watermark_remove：删除 PDF 水印（尽力而为：文字水印按文字搜索+红action 抹除；
  可选删除整页大图。图形/轮廓化艺术字水印无法定位，如实说明可能残留）。
- word_watermark / word_watermark_remove：OOXML 包级操作 —— header 追加 VML 艺术字
  （WordArt #_x0000_t136 textpath）或整页图片水印；删除 = 摘除 header/footer 中的
  水印 pict 节点。
- excel_watermark / excel_background_image：Excel 无原生背景 API → 包级操作
  （worksheet <picture r:id> + 关系 + media；参照 merge_split 的包级模式）。
- ppt_watermark：python-pptx 在 slide master 加旋转文字框/图片（母版形状随版式
  继承显示到全部幻灯片）。
- document_image_watermark：Word/Excel/PPT 包内 media 位图逐张加水印回写；
  PDF 内嵌图片 pymupdf extract → Pillow 加水印 → replace_image。

诚实边界（总方案 §0.5）：
- 删水印类均为「尽力而为」：复杂图形/轮廓化/嵌套水印删不干净时如实说明，不静默假装成功。
- PPT 水印透明度 python-pptx 不支持，用浅色字体模拟。
- Excel 水印以「工作表背景图」呈现（屏幕可见；背景图不随打印输出）。
"""

import io
import os
import re
import zipfile

from lxml import etree
from PIL import Image  # noqa: F401  _apply_wm/_wm_layer_for_size 用 Image.LANCZOS

from features.registry import (
    Feature, Param, register,
    MODE_FILES,
    PARAM_INT, PARAM_BOOL, PARAM_CHOICE, PARAM_FILE, PARAM_TEXT,
)
from features.content_common import RunUndo, save_inplace

CATEGORY = "文件水印"

_WORD_EXTS = [".docx"]
_EXCEL_EXTS = [".xlsx"]
_PPT_EXTS = [".pptx"]
_PDF_EXTS = [".pdf"]
DOC_IMAGE_EXTS = _WORD_EXTS + _EXCEL_EXTS + _PPT_EXTS + _PDF_EXTS
_IMAGE_EXTS = [".jpg", ".jpeg", ".png", ".bmp", ".gif", ".webp", ".tif", ".tiff"]

_RASTER_MEDIA_EXTS = (".png", ".jpg", ".jpeg", ".bmp", ".tif", ".tiff", ".gif")

# ── XML 命名空间 ──
NS_W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS_V = "urn:schemas-microsoft-com:vml"
NS_O = "urn:schemas-microsoft-com:office:office"
NS_W10 = "urn:schemas-microsoft-com:office:word"
NS_PKG_REL = "http://schemas.openxmlformats.org/package/2006/relationships"
NS_CT = "http://schemas.openxmlformats.org/package/2006/content-types"
NS_X_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"

# ── 水印颜色 ──
_WM_COLORS = [
    ("gray", "灰色", (150, 150, 150)),
    ("black", "黑色", (40, 40, 40)),
    ("white", "白色", (255, 255, 255)),
    ("red", "红色", (192, 0, 0)),
    ("blue", "蓝色", (40, 80, 192)),
]


# ════════ 水印参数与图层构建（图片/PDF/文档内图片共用） ════════

def _wm_param_set(scale_param=False):
    params = [
        Param("wm_type", "水印类型", PARAM_CHOICE, "text",
              options=[("text", "文字水印"), ("image", "图片水印")]),
        Param("text", "水印文字", PARAM_TEXT, "内部资料"),
        Param("wm_image", "水印图片", PARAM_FILE, "", help="水印类型=图片 时使用"),
        Param("mode", "铺设方式", PARAM_CHOICE, "tile",
              options=[("tile", "平铺"), ("single", "单枚居中")]),
        Param("angle", "旋转角度（度）", PARAM_INT, 45),
        Param("opacity", "不透明度 (1-100)", PARAM_INT, 30,
              help="图片水印时为合成前整图透明度"),
        Param("font_size", "水印字号（像素）", PARAM_INT, 36),
        Param("color", "文字颜色", PARAM_CHOICE, "gray", options=_WM_COLORS),
    ]
    if scale_param:
        params.append(Param("wm_pct", "水印占图片短边比例 (%)", PARAM_INT, 25,
                            help="文档内嵌图片按各自尺寸自适应水印大小"))
    return params


def _clamp(v, lo, hi, default):
    try:
        v = int(str(v).strip())
    except (TypeError, ValueError):
        return default
    return max(lo, min(hi, v))


def _load_font(size):
    """优先系统中文字体（微软雅黑 → 黑黑体 → 宋体），最后 arial/默认。"""
    from PIL import ImageFont
    windir = os.environ.get("WINDIR", "C:/Windows")
    for name in ("msyh.ttc", "msyhbd.ttc", "simhei.ttf", "simsun.ttc", "arial.ttf"):
        path = os.path.join(windir, "Fonts", name)
        if os.path.exists(path):
            try:
                return ImageFont.truetype(path, size)
            except Exception:
                continue
    return ImageFont.load_default()


def _text_layer(text, font_size, rgb, opacity_pct, angle):
    """渲染旋转后的文字水印 RGBA 图层。"""
    from PIL import Image, ImageDraw
    font = _load_font(font_size)
    probe = Image.new("RGBA", (4, 4))
    bbox = ImageDraw.Draw(probe).textbbox((0, 0), text, font=font)
    tw, th = bbox[2] - bbox[0], bbox[3] - bbox[1]
    pad = max(4, font_size // 4)
    layer = Image.new("RGBA", (tw + pad * 2, th + pad * 2), (0, 0, 0, 0))
    ImageDraw.Draw(layer).text((pad - bbox[0], pad - bbox[1]), text,
                               font=font, fill=rgb + (int(255 * opacity_pct / 100),))
    if angle % 360:
        layer = layer.rotate(angle % 360, expand=True, resample=Image.BICUBIC)
    return layer


def _paste_wm(base, wm, x, y):
    """alpha_composite 支持负偏移（自动裁剪越界部分）。"""
    if x >= base.width or y >= base.height or x + wm.width <= 0 or y + wm.height <= 0:
        return
    sx = sy = 0
    dx, dy = x, y
    if dx < 0:
        sx, dx = -dx, 0
    if dy < 0:
        sy, dy = -dy, 0
    w = min(wm.width - sx, base.width - dx)
    h = min(wm.height - sy, base.height - dy)
    if w <= 0 or h <= 0:
        return
    base.alpha_composite(wm.crop((sx, sy, sx + w, sy + h)), (dx, dy))


def _apply_wm(canvas, wm, mode):
    """把水印图层铺到 RGBA 画布上（tile 平铺 / single 居中）。"""
    if mode == "single":
        # 单枚：水印最长边缩放到画布最长边的一半
        scale = (max(canvas.size) * 0.5) / float(max(wm.size))
        if scale < 1:
            wm = wm.resize((max(1, int(wm.width * scale)),
                            max(1, int(wm.height * scale))), Image.LANCZOS)
        _paste_wm(canvas, wm, (canvas.width - wm.width) // 2,
                  (canvas.height - wm.height) // 2)
        return canvas
    step_x = max(1, int(wm.width * 1.6))
    step_y = max(1, int(wm.height * 1.6))
    for x in range(-(wm.width // 2), canvas.width, step_x):
        for y in range(-(wm.height // 2), canvas.height, step_y):
            _paste_wm(canvas, wm, x, y)
    return canvas


def _build_wm_layer(ctx):
    """按参数构建水印 RGBA 图层；失败返回 (None, 错误信息)。"""
    from PIL import Image
    wm_type = str(ctx.params.get("wm_type", "text") or "text")
    angle = _clamp(ctx.params.get("angle", 45), -180, 180, 45)
    if wm_type == "image":
        src = str(ctx.params.get("wm_image", "") or "").strip()
        if not src or not os.path.isfile(src):
            return None, "水印图片不存在: %s" % src
        try:
            wm = Image.open(src).convert("RGBA")
        except Exception as e:
            return None, "水印图片读取失败: %s" % e
        opacity = _clamp(ctx.params.get("opacity", 100), 1, 100, 100)
        if opacity < 100:
            alpha = wm.getchannel("A").point(lambda a: int(a * opacity / 100))
            wm.putalpha(alpha)
        if angle % 360:
            wm = wm.rotate(angle % 360, expand=True, resample=Image.BICUBIC)
        return wm, None
    text = str(ctx.params.get("text", "") or "").strip()
    if not text:
        return None, "水印文字不能为空"
    font_size = _clamp(ctx.params.get("font_size", 36), 4, 500, 36)
    opacity = _clamp(ctx.params.get("opacity", 30), 1, 100, 30)
    color_key = str(ctx.params.get("color", "gray") or "gray")
    rgb = next((c[2] for c in _WM_COLORS if c[0] == color_key), _WM_COLORS[0][2])
    return _text_layer(text, font_size, rgb, opacity, angle), None


def _wm_fail_all(ctx, err):
    for p in ctx.paths:
        ctx.fail(p, err)


# ════════ 图片加水印 ════════

def _run_image_watermark(ctx):
    from PIL import Image
    wm, err = _build_wm_layer(ctx)
    if wm is None:
        _wm_fail_all(ctx, err)
        return
    mode = str(ctx.params.get("mode", "tile") or "tile")
    undo = RunUndo(ctx, "图片添加水印")
    from features.image_tools import _split_image_inputs
    for path in _split_image_inputs(ctx):
        ctx.check_cancel()
        try:
            im = Image.open(path)
            if getattr(im, "is_animated", False):
                im.close()
                ctx.skip(path, "动态图（多帧）不支持加水印（会丢帧）")
                continue
            fmt = (im.format or "PNG").upper()
            canvas = _apply_wm(im.convert("RGBA"), wm, mode)
        except Exception as e:
            ctx.fail(path, "处理失败: %s" % e)
            continue
        try:
            buf = io.BytesIO()
            if fmt in ("JPEG", "MPO"):
                canvas.convert("RGB").save(buf, "JPEG", quality=92, optimize=True)
            elif fmt in ("PNG", "WEBP", "TIFF"):
                canvas.save(buf, fmt)
            else:  # GIF/BMP 等不支持 alpha 的格式落 RGB
                canvas.convert("RGB").save(buf, fmt)
            data = buf.getvalue()
        except Exception as e:
            im.close()
            ctx.fail(path, "保存失败: %s" % e)
            continue
        im.close()
        tmp = path + ".__efe_tmp__"
        try:
            undo.backup(path)
            with open(tmp, "wb") as f:
                f.write(data)
            os.replace(tmp, path)
            ctx.ok(path, "已添加%s水印" % ("平铺" if mode == "tile" else "单枚"))
        except Exception as e:
            try:
                if os.path.exists(tmp):
                    os.remove(tmp)
            except OSError:
                pass
            ctx.fail(path, "写入失败: %s" % e)
    undo.finalize()


# ════════ PDF 加水印 / 删除水印（pymupdf） ════════

def _run_pdf_watermark(ctx):
    import pymupdf
    from PIL import Image
    wm, err = _build_wm_layer(ctx)
    if wm is None:
        _wm_fail_all(ctx, err)
        return
    mode = str(ctx.params.get("mode", "tile") or "tile")
    undo = RunUndo(ctx, "PDF 添加水印")
    allowed = {e.lower() for e in _PDF_EXTS}
    for path in ctx.paths:
        ctx.check_cancel()
        if not os.path.isfile(path) or os.path.splitext(path)[1].lower() not in allowed:
            ctx.skip(path, "不支持的文件类型（仅支持 .pdf）")
            continue
        doc = None
        try:
            doc = pymupdf.open(path)
            if doc.needs_pass:
                doc.close()
                ctx.skip(path, "PDF 已加密，无法添加水印")
                continue
            cache = {}
            for page in doc:
                rect = page.rect
                key = (int(rect.width), int(rect.height))
                if key not in cache:
                    canvas = _apply_wm(Image.new("RGBA", key, (0, 0, 0, 0)), wm, mode)
                    buf = io.BytesIO()
                    canvas.save(buf, "PNG")
                    cache[key] = buf.getvalue()
                page.insert_image(rect, stream=cache[key], overlay=True)
            produced = lambda tmp: doc.save(tmp, garbage=3, deflate=True)
            save_inplace(ctx, undo, path, produced, closer=doc.close)
            doc = None
            ctx.ok(path, "已添加%s水印" % ("平铺" if mode == "tile" else "单枚"))
        except Exception as e:
            if doc is not None:
                try:
                    doc.close()
                except Exception:
                    pass
            ctx.fail(path, "加水印失败: %s" % e)
    undo.finalize()


def _run_pdf_watermark_remove(ctx):
    import pymupdf
    text = str(ctx.params.get("text", "") or "").strip()
    drop_images = bool(ctx.params.get("remove_full_page_images", False))
    undo = RunUndo(ctx, "删除 PDF 水印")
    allowed = {e.lower() for e in _PDF_EXTS}
    for path in ctx.paths:
        ctx.check_cancel()
        if not os.path.isfile(path) or os.path.splitext(path)[1].lower() not in allowed:
            ctx.skip(path, "不支持的文件类型（仅支持 .pdf）")
            continue
        doc = None
        try:
            doc = pymupdf.open(path)
            if doc.needs_pass:
                doc.close()
                ctx.skip(path, "PDF 已加密，无法删除水印")
                continue
            hits_text = 0
            hits_img = 0
            for page in doc:
                if text:
                    rects = page.search_for(text)
                    if rects:
                        for r in rects:
                            page.add_redact_annot(r)
                        page.apply_redactions(
                            images=getattr(pymupdf, "PDF_REDACT_IMAGE_NONE", 0))
                        hits_text += len(rects)
                if drop_images and hasattr(page, "delete_image"):
                    area = page.rect.width * page.rect.height
                    xrefs = set()
                    for info in page.get_image_info(xrefs=True):
                        bx = info.get("bbox")
                        if not bx:
                            continue
                        w = max(0.0, bx[2] - bx[0])
                        h = max(0.0, bx[3] - bx[1])
                        if area and w * h >= area * 0.6:
                            xrefs.add(info["xref"])
                    for xref in xrefs:
                        try:
                            page.delete_image(xref)
                            hits_img += 1
                        except Exception:
                            pass
            if not hits_text and not hits_img:
                doc.close()
                ctx.skip(path, "未发现可定位的水印（图形/轮廓化艺术字水印无法按"
                               "文字搜索，可提供水印文字或开启整页图片删除）")
                continue
            detail = []
            if hits_text:
                detail.append("抹除文字 %d 处" % hits_text)
            if hits_img:
                detail.append("删除整页大图 %d 张" % hits_img)
            produced = lambda tmp: doc.save(tmp, garbage=3, deflate=True)
            save_inplace(ctx, undo, path, produced, closer=doc.close)
            doc = None
            ctx.ok(path, "尽力而为完成：%s（复杂图形/嵌套水印可能残留）" % "、".join(detail))
        except Exception as e:
            if doc is not None:
                try:
                    doc.close()
                except Exception:
                    pass
            ctx.fail(path, "删除水印失败: %s" % e)
    undo.finalize()


# ════════ OOXML 包级通用（读/写/关系/内容类型） ════════

def _read_zip_parts(path):
    """读 zip → (parts dict, 条目顺序列表)。损坏抛异常。"""
    with zipfile.ZipFile(path) as z:
        if z.testzip() is not None:
            raise ValueError("ZIP 结构校验失败")
        names = [i.filename for i in z.infolist()]
        parts = {n: z.read(n) for n in names}
    return parts, names


def _write_zip_parts(path, parts, order):
    tmp = path + ".__efe_tmp__"
    with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED, compresslevel=9) as z:
        for n in order:
            z.writestr(n, parts[n])
    os.replace(tmp, path)


def _ct_ensure_default(parts, order, ext):
    """[Content_Types].xml 注册 Default 扩展（png/jpg/gif/bmp/tiff）。"""
    ext = ext.lower().lstrip(".")
    mimes = {"png": "image/png", "jpg": "image/jpeg", "jpeg": "image/jpeg",
             "gif": "image/gif", "bmp": "image/bmp", "tif": "image/tiff",
             "tiff": "image/tiff"}
    if ext not in mimes:
        return
    root = etree.fromstring(parts["[Content_Types].xml"])
    for d in root.findall("{%s}Default" % NS_CT):
        if (d.get("Extension") or "").lower() == ext:
            return
    d = etree.SubElement(root, "{%s}Default" % NS_CT)
    d.set("Extension", ext)
    d.set("ContentType", mimes[ext])
    parts["[Content_Types].xml"] = etree.tostring(
        root, xml_declaration=True, encoding="UTF-8", standalone=True)


def _next_rid(rels_root):
    ns = "{%s}" % NS_PKG_REL
    top = 0
    for rel in rels_root.findall(ns + "Relationship"):
        m = re.match(r"rId(\d+)$", rel.get("Id") or "")
        if m:
            top = max(top, int(m.group(1)))
    return "rId%d" % (top + 1)


def _ensure_rels(parts, order, rels_name):
    """取（或创建）xxx/_rels/xxx.xml.rels 根；返回 (rels_root, 是否新建)。"""
    if rels_name in parts:
        return etree.fromstring(parts[rels_name]), False
    root = etree.fromstring(
        b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        b'<Relationships xmlns="%s"/>' % NS_PKG_REL.encode())
    return root, True


def _store_rels(parts, order, rels_name, root, created):
    if created and rels_name not in order:
        order.append(rels_name)
    parts[rels_name] = etree.tostring(
        root, xml_declaration=True, encoding="UTF-8", standalone=True)


def _unique_media_name(parts, media_dir, ext):
    n = 1
    while ("%s/image%d.%s" % (media_dir, n, ext)) in parts:
        n += 1
    return "%s/image%d.%s" % (media_dir, n, ext)


# ════════ Word 加/删水印（OOXML 包级） ════════

_T136_SHAPE_TYPE = (
    '<v:shapetype id="_x0000_t136" coordsize="21600,21600" o:spt="136" '
    'adj="10800" path="m@7,l@8,m@5,21600l@6,21600e">'
    '<v:formulas>'
    '<v:f eqn="sum #0 0 10800"/>'
    '<v:f eqn="prod #0 2 1"/>'
    '<v:f eqn="sum 21600 0 @1"/>'
    '<v:f eqn="sum 0 0 @2"/>'
    '<v:f eqn="sum 21600 0 @3"/>'
    '<v:f eqn="if @0 @3 0"/>'
    '<v:f eqn="if @0 21600 @1"/>'
    '<v:f eqn="if @0 0 @2"/>'
    '<v:f eqn="if @0 @4 21600"/>'
    '<v:f eqn="mid @5 @6"/>'
    '<v:f eqn="mid @8 @5"/>'
    '<v:f eqn="mid @7 @8"/>'
    '<v:f eqn="mid @6 @7"/>'
    '<v:f eqn="sum @6 0 @5"/>'
    '</v:formulas>'
    '<v:path textpathok="t" o:connecttype="custom" '
    'o:connectlocs="@9,0;@10,10800;@11,21600;@12,10800" '
    'o:connectangles="270,180,90,0"/>'
    '<v:textpath on="t" fitshape="t"/>'
    '<v:handles><v:h position="#0,bottomRight" xrange="6629,14971"/></v:handles>'
    '<o:lock v:ext="edit" text="t" shapetype="t"/>'
    '</v:shapetype>'
)

_WM_COLORS_VML = {"gray": "silver", "black": "black", "white": "white",
                  "red": "red", "blue": "blue"}


def _vml_nsdecl():
    return ('xmlns:w="%s" xmlns:r="%s" xmlns:v="%s" xmlns:o="%s" xmlns:w10="%s"'
            % (NS_W, NS_R, NS_V, NS_O, NS_W10))


def _word_text_wm_paragraph(text, color_key, opacity_pct):
    """WordArt #_x0000_t136 水印段落（对齐 Word 自带水印结构）。"""
    fill = _WM_COLORS_VML.get(color_key, "silver")
    frag = (
        '<w:p %s>'
        '<w:pPr><w:pStyle w:val="Header"/></w:pPr>'
        '<w:r><w:rPr><w:noProof/></w:rPr><w:pict>'
        '%s'
        '<v:shape id="PowerPlusWaterMarkObject357476642" '
        'o:spid="_x0000_s2049" type="#_x0000_t136" '
        'style="position:absolute;margin-left:0;margin-top:0;width:524.5pt;'
        'height:206.05pt;rotation:315;z-index:-251654144;'
        'mso-position-horizontal:center;mso-position-horizontal-relative:margin;'
        'mso-position-vertical:center;mso-position-vertical-relative:margin" '
        'o:allowincell="f" fillcolor="%s" stroked="f">'
        '<v:fill opacity="%.2f"/>'
        '<v:textpath style="font-family:&quot;Calibri&quot;;font-size:1pt" '
        'string="%s"/>'
        '</v:shape>'
        '</w:pict></w:r></w:p>'
    ) % (_vml_nsdecl(), _T136_SHAPE_TYPE, fill,
         max(0.05, min(1.0, opacity_pct / 100.0)),
         text.replace("&", "&amp;").replace("<", "&lt;")
             .replace(">", "&gt;").replace('"', "&quot;"))
    return etree.fromstring(frag.encode("utf-8"))


def _word_page_size_pt(parts):
    """从 document.xml 第一个 sectPr 取页面尺寸（twips → pt）；缺省 A4。"""
    try:
        root = etree.fromstring(parts["word/document.xml"])
        sect = root.find("{%s}body/{%s}sectPr" % (NS_W, NS_W))
        if sect is None:
            for s in root.iter("{%s}sectPr" % NS_W):
                sect = s
                break
        if sect is not None:
            pg = sect.find("{%s}pgSz" % NS_W)
            if pg is not None:
                w = int(pg.get("{%s}w" % NS_W, "11906"))
                h = int(pg.get("{%s}h" % NS_W, "16838"))
                return w / 20.0, h / 20.0
    except Exception:
        pass
    return 595.3, 841.9  # A4


def _word_image_wm_paragraph(parts, order, header_name, img_bytes, img_ext):
    """整页图片水印段落：写 media 部件 + header 关系，返回段落元素。"""
    media_name = _unique_media_name(parts, "word/media", img_ext)
    parts[media_name] = img_bytes
    if media_name not in order:
        order.append(media_name)
    _ct_ensure_default(parts, order, img_ext)

    rels_name = "word/_rels/%s.rels" % os.path.basename(header_name)
    rels_root, created = _ensure_rels(parts, order, rels_name)
    rid = _next_rid(rels_root)
    rel = etree.SubElement(rels_root, "{%s}Relationship" % NS_PKG_REL)
    rel.set("Id", rid)
    rel.set("Type", NS_R + "/image")
    rel.set("Target", "../" + media_name[len("word/"):])
    _store_rels(parts, order, rels_name, rels_root, created)

    w_pt, h_pt = _word_page_size_pt(parts)
    frag = (
        '<w:p %s><w:r><w:rPr><w:noProof/></w:rPr><w:pict>'
        '<v:shape id="PowerPlusWaterMarkImage1" o:spid="_x0000_s2041" '
        'style="position:absolute;margin-left:0;margin-top:0;width:%.1fpt;'
        'height:%.1fpt;rotation:315;z-index:-251654144;'
        'mso-position-horizontal:center;mso-position-horizontal-relative:margin;'
        'mso-position-vertical:center;mso-position-vertical-relative:margin" '
        'o:allowincell="f">'
        '<v:imagedata r:id="%s" o:title="watermark"/>'
        '</v:shape>'
        '</w:pict></w:r></w:p>'
    ) % (_vml_nsdecl(), w_pt, h_pt, rid)
    return etree.fromstring(frag.encode("utf-8"))


def _word_ensure_header(parts, order):
    """保证存在至少一个 header 部件；返回 header 部件名列表。"""
    rels_name = "word/_rels/document.xml.rels"
    root, created = _ensure_rels(parts, order, rels_name)
    headers = []
    for rel in root.findall("{%s}Relationship" % NS_PKG_REL):
        if (rel.get("Type") or "").endswith("/header"):
            target = rel.get("Target") or ""
            name = "word/" + target.lstrip("/") if not target.startswith("word/") else target
            name = os.path.normpath(name).replace("\\", "/")
            if name in parts:
                headers.append(name)
    if headers:
        return headers

    # 无 header：创建 header1 + 关系 + 内容类型 + sectPr headerReference
    n = 1
    while "word/header%d.xml" % n in parts:
        n += 1
    header_name = "word/header%d.xml" % n
    parts[header_name] = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<w:hdr %s><w:p/></w:hdr>' % _vml_nsdecl()).encode("utf-8")
    if header_name not in order:
        order.append(header_name)
    ct_root = etree.fromstring(parts["[Content_Types].xml"])
    o = etree.SubElement(ct_root, "{%s}Override" % NS_CT)
    o.set("PartName", "/" + header_name)
    o.set("ContentType", "application/vnd.openxmlformats-officedocument"
                         ".wordprocessingml.header+xml")
    parts["[Content_Types].xml"] = etree.tostring(
        ct_root, xml_declaration=True, encoding="UTF-8", standalone=True)

    rid = _next_rid(root)
    rel = etree.SubElement(root, "{%s}Relationship" % NS_PKG_REL)
    rel.set("Id", rid)
    rel.set("Type", NS_R + "/header")
    rel.set("Target", os.path.basename(header_name))
    _store_rels(parts, order, rels_name, root, created)

    doc_root = etree.fromstring(parts["word/document.xml"])
    body = doc_root.find("{%s}body" % NS_W)
    if body is None:
        raise ValueError("document.xml 缺少 w:body")
    sect = body.find("{%s}sectPr" % NS_W)
    if sect is None:
        sect = etree.SubElement(body, "{%s}sectPr" % NS_W)
        etree.SubElement(sect, "{%s}pgSz" % NS_W).set("w", "11906")
        sect.find("{%s}pgSz" % NS_W).set("h", "16838")
    ref = etree.Element("{%s}headerReference" % NS_W)
    ref.set("{%s}type" % NS_W, "default")
    ref.set("{%s}id" % NS_R, rid)
    sect.insert(0, ref)
    parts["word/document.xml"] = etree.tostring(
        doc_root, xml_declaration=True, encoding="UTF-8", standalone=True)
    return [header_name]


def _run_word_watermark(ctx):
    text = ""
    wm_type = str(ctx.params.get("wm_type", "text") or "text")
    opacity = _clamp(ctx.params.get("opacity", 30), 1, 100, 30)
    color_key = str(ctx.params.get("color", "gray") or "gray")
    if wm_type == "text":
        text = str(ctx.params.get("text", "") or "").strip()
        if not text:
            _wm_fail_all(ctx, "水印文字不能为空")
            return
    else:
        src = str(ctx.params.get("wm_image", "") or "").strip()
        if not src or not os.path.isfile(src):
            _wm_fail_all(ctx, "水印图片不存在: %s" % src)
            return
    undo = RunUndo(ctx, "添加 Word 水印")
    allowed = {e.lower() for e in _WORD_EXTS}
    for path in ctx.paths:
        ctx.check_cancel()
        if not os.path.isfile(path) or os.path.splitext(path)[1].lower() not in allowed:
            ctx.skip(path, "不支持的文件类型（仅支持 .docx）")
            continue
        try:
            parts, order = _read_zip_parts(path)
            headers = _word_ensure_header(parts, order)
            for h in headers:
                hroot = etree.fromstring(parts[h])
                if wm_type == "text":
                    hroot.append(_word_text_wm_paragraph(text, color_key, opacity))
                else:
                    with open(ctx.params.get("wm_image"), "rb") as f:
                        img = f.read()
                    ext = os.path.splitext(ctx.params.get("wm_image"))[1].lstrip(".").lower() or "png"
                    hroot.append(_word_image_wm_paragraph(parts, order, h, img, ext))
                parts[h] = etree.tostring(
                    hroot, xml_declaration=True, encoding="UTF-8", standalone=True)
            undo.backup(path)
            _write_zip_parts(path, parts, order)
            ctx.ok(path, "已添加%s水印（页眉 %s）"
                   % ("文字" if wm_type == "text" else "图片",
                      "、".join(os.path.basename(x) for x in headers)))
        except Exception as e:
            ctx.fail(path, "添加水印失败: %s" % e)
    undo.finalize()


def _run_word_watermark_remove(ctx):
    undo = RunUndo(ctx, "删除 Word 水印")
    allowed = {e.lower() for e in _WORD_EXTS}
    for path in ctx.paths:
        ctx.check_cancel()
        if not os.path.isfile(path) or os.path.splitext(path)[1].lower() not in allowed:
            ctx.skip(path, "不支持的文件类型（仅支持 .docx）")
            continue
        try:
            parts, order = _read_zip_parts(path)
            total = 0
            touched = []
            for name in list(parts.keys()):
                base = name.rsplit("/", 1)[-1]
                if not re.match(r"^(header|footer)\d*\.xml$", base) or not name.startswith("word/"):
                    continue
                root = etree.fromstring(parts[name])
                removed = 0
                for pict in list(root.iter("{%s}pict" % NS_W)):
                    is_wm = pict.find(".//{%s}textpath" % NS_V) is not None or any(
                        (s.get("type") or "") == "#_x0000_t136"
                        for s in pict.iter("{%s}shape" % NS_V))
                    if not is_wm:
                        continue
                    parent = pict.getparent()
                    if parent is None:
                        continue
                    parent.remove(pict)
                    removed += 1
                    # 清理空 run / 空段落
                    run = parent
                    if run.tag == "{%s}r" % NS_W and len(run) == 1 and run[0].tag == "{%s}rPr" % NS_W:
                        para = run.getparent()
                        para.remove(run)
                        if para.tag == "{%s}p" % NS_W and para.find("{%s}r" % NS_W) is None \
                                and para.find(".//{%s}pict" % NS_W) is None:
                            pp = para.getparent()
                            if pp is not None:
                                pp.remove(para)
                if removed:
                    parts[name] = etree.tostring(
                        root, xml_declaration=True, encoding="UTF-8", standalone=True)
                    total += removed
                    touched.append(os.path.basename(name))
            if not total:
                ctx.skip(path, "未发现 VML 艺术字水印（图片型/图形水印请用对应功能处理）")
                continue
            undo.backup(path)
            _write_zip_parts(path, parts, order)
            ctx.ok(path, "移除水印节点 %d 个（%s）" % (total, "、".join(touched)))
        except Exception as e:
            ctx.fail(path, "删除水印失败: %s" % e)
    undo.finalize()


# ════════ Excel 加水印 / 背景图片（OOXML 包级） ════════

def _excel_sheet_parts(parts):
    return [n for n in parts
            if re.match(r"^xl/worksheets/sheet\d+\.xml$", n)]


def _excel_set_background(parts, order, img_bytes, img_ext):
    """为全部 sheet 设置背景图片（worksheet <picture r:id> + 关系 + media）。"""
    media_name = _unique_media_name(parts, "xl/media", img_ext)
    parts[media_name] = img_bytes
    if media_name not in order:
        order.append(media_name)
    _ct_ensure_default(parts, order, img_ext)

    sheets = _excel_sheet_parts(parts)
    if not sheets:
        raise ValueError("未找到工作表")
    for sheet in sheets:
        rels_name = "xl/worksheets/_rels/%s.rels" % os.path.basename(sheet)
        rels_root, created = _ensure_rels(parts, order, rels_name)
        rid = _next_rid(rels_root)
        rel = etree.SubElement(rels_root, "{%s}Relationship" % NS_PKG_REL)
        rel.set("Id", rid)
        rel.set("Type", NS_R + "/image")
        rel.set("Target", "../" + media_name[len("xl/"):])
        _store_rels(parts, order, rels_name, rels_root, created)

        root = etree.fromstring(parts[sheet])
        for old in root.findall("{%s}picture" % NS_X_MAIN):
            root.remove(old)
        pic = etree.Element("{%s}picture" % NS_X_MAIN)
        pic.set("{%s}id" % NS_R, rid)
        # schema 位置：picture 在 oleObjects/controls/webPublishItems/tableParts/extLst 之前
        anchor = None
        for tag in ("oleObjects", "controls", "webPublishItems", "tableParts", "extLst"):
            found = root.find("{%s}%s" % (NS_X_MAIN, tag))
            if found is not None:
                anchor = found
                break
        if anchor is not None:
            anchor.addprevious(pic)
        else:
            root.append(pic)
        parts[sheet] = etree.tostring(
            root, xml_declaration=True, encoding="UTF-8", standalone=True)
    return len(sheets)


def _excel_clear_background(parts, order):
    """删除全部 sheet 的背景图片元素及其关系（media 部件保留，避免误删共用图）。"""
    removed = 0
    sheets = _excel_sheet_parts(parts)
    for sheet in sheets:
        root = etree.fromstring(parts[sheet])
        rids = []
        for pic in root.findall("{%s}picture" % NS_X_MAIN):
            rid = pic.get("{%s}id" % NS_R)
            if rid:
                rids.append(rid)
            root.remove(pic)
        if not rids:
            parts[sheet] = etree.tostring(
                root, xml_declaration=True, encoding="UTF-8", standalone=True)
            continue
        removed += len(rids)
        rels_name = "xl/worksheets/_rels/%s.rels" % os.path.basename(sheet)
        if rels_name in parts:
            rels_root = etree.fromstring(parts[rels_name])
            for rel in list(rels_root.findall("{%s}Relationship" % NS_PKG_REL)):
                if (rel.get("Id") or "") in rids:
                    rels_root.remove(rel)
            parts[rels_name] = etree.tostring(
                rels_root, xml_declaration=True, encoding="UTF-8", standalone=True)
        parts[sheet] = etree.tostring(
            root, xml_declaration=True, encoding="UTF-8", standalone=True)
    return removed


def _run_excel_watermark(ctx):
    from PIL import Image
    wm, err = _build_wm_layer(ctx)
    if wm is None:
        _wm_fail_all(ctx, err)
        return
    buf = io.BytesIO()
    wm.save(buf, "PNG")
    undo = RunUndo(ctx, "添加 Excel 水印")
    allowed = {e.lower() for e in _EXCEL_EXTS}
    for path in ctx.paths:
        ctx.check_cancel()
        if not os.path.isfile(path) or os.path.splitext(path)[1].lower() not in allowed:
            ctx.skip(path, "不支持的文件类型（仅支持 .xlsx）")
            continue
        try:
            parts, order = _read_zip_parts(path)
            n = _excel_set_background(parts, order, buf.getvalue(), "png")
            undo.backup(path)
            _write_zip_parts(path, parts, order)
            ctx.ok(path, "已为 %d 个工作表添加背景水印（屏幕显示；背景图不随打印输出，"
                         "打印可见请用 PDF 水印）" % n)
        except Exception as e:
            ctx.fail(path, "添加水印失败: %s" % e)
    undo.finalize()


def _run_excel_background(ctx):
    action = str(ctx.params.get("action", "add") or "add").lower()
    undo = RunUndo(ctx, "Excel 背景图片")
    if action == "remove":
        allowed = {e.lower() for e in _EXCEL_EXTS}
        for path in ctx.paths:
            ctx.check_cancel()
            if not os.path.isfile(path) or os.path.splitext(path)[1].lower() not in allowed:
                ctx.skip(path, "不支持的文件类型（仅支持 .xlsx）")
                continue
            try:
                parts, order = _read_zip_parts(path)
                n = _excel_clear_background(parts, order)
                if not n:
                    ctx.skip(path, "未发现背景图片")
                    continue
                undo.backup(path)
                _write_zip_parts(path, parts, order)
                ctx.ok(path, "已移除 %d 个工作表的背景图片" % n)
            except Exception as e:
                ctx.fail(path, "删除背景失败: %s" % e)
        undo.finalize()
        return
    # 添加
    src = str(ctx.params.get("bg_image", "") or "").strip()
    if not src or not os.path.isfile(src):
        _wm_fail_all(ctx, "背景图片不存在: %s" % src)
        return
    ext = os.path.splitext(src)[1].lstrip(".").lower() or "png"
    try:
        with open(src, "rb") as f:
            img = f.read()
    except Exception as e:
        _wm_fail_all(ctx, "背景图片读取失败: %s" % e)
        return
    allowed = {e.lower() for e in _EXCEL_EXTS}
    for path in ctx.paths:
        ctx.check_cancel()
        if not os.path.isfile(path) or os.path.splitext(path)[1].lower() not in allowed:
            ctx.skip(path, "不支持的文件类型（仅支持 .xlsx）")
            continue
        try:
            parts, order = _read_zip_parts(path)
            n = _excel_set_background(parts, order, img, ext)
            undo.backup(path)
            _write_zip_parts(path, parts, order)
            ctx.ok(path, "已为 %d 个工作表设置背景图片" % n)
        except Exception as e:
            ctx.fail(path, "设置背景失败: %s" % e)
    undo.finalize()


# ════════ PPT 加水印（python-pptx，slide master） ════════

def _run_ppt_watermark(ctx):
    from pptx import Presentation
    from pptx.dml.color import RGBColor
    from pptx.util import Pt
    wm_type = str(ctx.params.get("wm_type", "text") or "text")
    mode = str(ctx.params.get("mode", "tile") or "tile")
    angle = _clamp(ctx.params.get("angle", 45), -180, 180, 45)
    color_key = str(ctx.params.get("color", "gray") or "gray")
    rgb = next((c[2] for c in _WM_COLORS if c[0] == color_key), _WM_COLORS[0][2])
    color = RGBColor(*rgb)
    undo = RunUndo(ctx, "添加 PPT 水印")
    allowed = {e.lower() for e in _PPT_EXTS}
    for path in ctx.paths:
        ctx.check_cancel()
        if not os.path.isfile(path) or os.path.splitext(path)[1].lower() not in allowed:
            ctx.skip(path, "不支持的文件类型（仅支持 .pptx）")
            continue
        try:
            if wm_type == "text":
                text = str(ctx.params.get("text", "") or "").strip()
                if not text:
                    raise ValueError("水印文字不能为空")
                font_size = _clamp(ctx.params.get("font_size", 36), 4, 500, 36)
            else:
                src = str(ctx.params.get("wm_image", "") or "").strip()
                if not src or not os.path.isfile(src):
                    raise ValueError("水印图片不存在: %s" % src)
            prs = Presentation(path)
            sw, sh = prs.slide_width, prs.slide_height
            for master in prs.slide_masters:
                if wm_type == "text":
                    _ppt_tile_text(master, text, font_size, color, mode,
                                   sw, sh, angle)
                else:
                    _ppt_tile_image(master, src, mode, sw, sh, angle)
            produced = lambda tmp: prs.save(tmp)
            save_inplace(ctx, undo, path, produced)
            ctx.ok(path, "已在母版添加%s水印（随版式显示到全部幻灯片）"
                   % ("文字" if wm_type == "text" else "图片"))
        except Exception as e:
            ctx.fail(path, "添加水印失败: %s" % e)
    undo.finalize()


def _ppt_spTree(master):
    return master.shapes._spTree


def _ppt_next_id(master):
    top = 0
    for el in _ppt_spTree(master).iter():
        try:
            v = int(el.get("id", "0"))
        except (TypeError, ValueError):
            continue
        top = max(top, v)
    return top + 1


def _ppt_add_sp_xml(master, xml):
    from pptx.oxml import parse_xml
    _ppt_spTree(master).append(parse_xml(xml))


def _ppt_tile_text(master, text, font_size, color, mode, sw, sh, angle):
    """MasterShapes 无 add_textbox → 直接向母版 spTree 注入 p:sp 文本框。"""
    rot = int((360 - angle % 360) % 360 * 60000)  # PowerPoint 顺时针为正，×60000
    hexc = "%02X%02X%02X" % color
    esc = (text.replace("&", "&amp;").replace("<", "&lt;")
               .replace(">", "&gt;").replace('"', "&quot;"))
    nsdecl = ('xmlns:p="%s" xmlns:a="%s"'
              % ("http://schemas.openxmlformats.org/presentationml/2006/main",
                 "http://schemas.openxmlformats.org/drawingml/2006/main"))
    if mode == "single":
        boxes = [((sw - int(sw * 0.6)) // 2, (sh - int(sh * 0.3)) // 2,
                  int(sw * 0.6), int(sh * 0.3))]
    else:
        boxes = []
        step_x, step_y = int(sw * 0.38), int(sh * 0.26)
        for r in range(5):
            for c in range(3):
                boxes.append((int(c * step_x - sw * 0.12),
                              int(r * step_y - sh * 0.1),
                              int(sw * 0.45), int(sh * 0.22)))
    for left, top, w, h in boxes:
        sid = _ppt_next_id(master)
        xml = (
            '<p:sp %s>'
            '<p:nvSpPr><p:cNvPr id="%d" name="WM%d"/>'
            '<p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>'
            '<p:spPr><a:xfrm rot="%d">'
            '<a:off x="%d" y="%d"/><a:ext cx="%d" cy="%d"/></a:xfrm>'
            '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>'
            '<p:txBody><a:bodyPr wrap="square"/><a:lstStyle/>'
            '<a:p><a:pPr algn="ctr"/>'
            '<a:r><a:rPr lang="zh-CN" sz="%d" dirty="0">'
            '<a:solidFill><a:srgbClr val="%s"/></a:solidFill></a:rPr>'
            '<a:t>%s</a:t></a:r></a:p>'
            '</p:txBody></p:sp>'
        ) % (nsdecl, sid, sid, rot, left, top, w, h,
             font_size * 100, hexc, esc)
        _ppt_add_sp_xml(master, xml)


def _ppt_tile_image(master, src, mode, sw, sh, angle):
    """母版加图片：get_or_add_image_part 建关系，spTree 注入 p:pic。"""
    from pptx.oxml import parse_xml
    rot = int((360 - angle % 360) % 360 * 60000)
    image_part, rId = master.part.get_or_add_image_part(src)
    from PIL import Image as _PImage
    with _PImage.open(src) as im:
        iw, ih = im.size
    if mode == "single":
        pw = int(sw * 0.5)
        ph = int(pw * ih / max(1, iw))
        spots = [((sw - pw) // 2, (sh - ph) // 2, pw, ph)]
    else:
        pw = int(sw * 0.35)
        ph = int(pw * ih / max(1, iw))
        spots = [(int(c * sw * 0.36 - sw * 0.1),
                  int(r * sh * 0.25 - sh * 0.08), pw, ph)
                 for r in range(5) for c in range(3)]
    nsdecl = ('xmlns:p="%s" xmlns:a="%s" xmlns:r="%s"'
              % ("http://schemas.openxmlformats.org/presentationml/2006/main",
                 "http://schemas.openxmlformats.org/drawingml/2006/main",
                 "http://schemas.openxmlformats.org/officeDocument/2006/relationships"))
    for left, top, w, h in spots:
        sid = _ppt_next_id(master)
        xml = (
            '<p:pic %s>'
            '<p:nvPicPr><p:cNvPr id="%d" name="WM%d"/>'
            '<p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr>'
            '<p:nvPr/></p:nvPicPr>'
            '<p:blipFill><a:blip r:embed="%s"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>'
            '<p:spPr><a:xfrm rot="%d">'
            '<a:off x="%d" y="%d"/><a:ext cx="%d" cy="%d"/></a:xfrm>'
            '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>'
            '</p:pic>'
        ) % (nsdecl, sid, sid, rId, rot, left, top, w, h)
        _ppt_add_sp_xml(master, xml)


# ════════ 文档中的图片加水印（Word/Excel/PPT 包级 + PDF pymupdf） ════════

def _wm_layer_for_size(ctx, wm_src, width, height):
    """按目标图片尺寸自适应缩放水印图层（wm_pct 占短边比例）。"""
    from PIL import Image
    pct = _clamp(ctx.params.get("wm_pct", 25), 5, 100, 25)
    target = max(20, int(min(width, height) * pct / 100.0))
    scale = target / float(max(wm_src.size))
    if scale >= 1:
        return wm_src
    return wm_src.resize((max(1, int(wm_src.width * scale)),
                          max(1, int(wm_src.height * scale))), Image.LANCZOS)


def _watermark_one_media(ctx, wm_src, data, name):
    """给单张 media 位图加水印；返回新 bytes 或 None（不适用/失败保持原样）。"""
    from PIL import Image
    ext = os.path.splitext(name)[1].lower()
    try:
        im = Image.open(io.BytesIO(data))
        if getattr(im, "is_animated", False) or im.width < 64 or im.height < 64:
            return None
        fmt = (im.format or "PNG").upper()
        wm = _wm_layer_for_size(ctx, wm_src, im.width, im.height)
        canvas = _apply_wm(im.convert("RGBA"), wm, str(ctx.params.get("mode", "tile") or "tile"))
        buf = io.BytesIO()
        if fmt in ("JPEG", "MPO"):
            canvas.convert("RGB").save(buf, "JPEG", quality=92, optimize=True)
        elif fmt in ("PNG", "WEBP", "TIFF"):
            canvas.save(buf, fmt)
        else:
            canvas.convert("RGB").save(buf, fmt)
        return buf.getvalue()
    except Exception:
        return None


def _run_document_image_watermark(ctx):
    wm, err = _build_wm_layer(ctx)
    if wm is None:
        _wm_fail_all(ctx, err)
        return
    undo = RunUndo(ctx, "文档中的图片添加水印")
    office = {e.lower() for e in _WORD_EXTS + _EXCEL_EXTS + _PPT_EXTS}
    pdf = {e.lower() for e in _PDF_EXTS}
    for path in ctx.paths:
        ctx.check_cancel()
        if not os.path.isfile(path):
            ctx.skip(path, "路径不存在")
            continue
        ext = os.path.splitext(path)[1].lower()
        try:
            if ext in office:
                parts, order = _read_zip_parts(path)
                media = [n for n in order
                         if "/media/" in n.lower()
                         and n.lower().endswith(_RASTER_MEDIA_EXTS)]
                if not media:
                    ctx.skip(path, "文档中没有可处理的位图（SVG/EMF 等矢量图暂不支持）")
                    continue
                count = 0
                for name in media:
                    new = _watermark_one_media(ctx, wm, parts[name], name)
                    if new is not None:
                        parts[name] = new
                        count += 1
                undo.backup(path)
                _write_zip_parts(path, parts, order)
                ctx.ok(path, "已给 %d 张内嵌图片添加水印（共 %d 张位图）"
                       % (count, len(media)))
            elif ext in pdf:
                _pdf_images_watermark(ctx, undo, path, wm)
            else:
                ctx.skip(path, "不支持的文件类型（仅支持 docx/xlsx/pptx/pdf）")
        except Exception as e:
            ctx.fail(path, "加水印失败: %s" % e)
    undo.finalize()


def _pdf_images_watermark(ctx, undo, path, wm_src):
    import pymupdf
    from PIL import Image
    doc = None
    try:
        doc = pymupdf.open(path)
        if doc.needs_pass:
            doc.close()
            ctx.skip(path, "PDF 已加密，无法处理内嵌图片")
            return
        mode = str(ctx.params.get("mode", "tile") or "tile")
        seen = set()
        count = 0
        total = 0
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
                total += 1
                new = _watermark_one_media(ctx, wm_src, info["image"],
                                           "img." + (info.get("ext") or "png"))
                if new is None:
                    continue
                try:
                    page.replace_image(xref, stream=new)
                    count += 1
                except Exception:
                    pass
        if not count:
            doc.close()
            ctx.skip(path, "没有可处理/可替换的内嵌位图")
            return
        produced = lambda tmp: doc.save(tmp, garbage=3, deflate=True)
        save_inplace(ctx, undo, path, produced, closer=doc.close)
        ctx.ok(path, "已给 %d/%d 张内嵌图片添加水印" % (count, total))
    except Exception as e:
        if doc is not None:
            try:
                doc.close()
            except Exception:
                pass
        ctx.fail(path, "加水印失败: %s" % e)


# ════════ 注册 ════════

register(Feature(
    id="word_watermark",
    name="添加 Word 水印",
    category=CATEGORY,
    desc="批量给 Word 文件添加文字或图片水印：文字走页眉 VML 艺术字（WordArt，"
         "斜置平铺观感），图片为整页衬于文字下方；仅支持 .docx。",
    input_mode=MODE_FILES,
    accepted_exts=_WORD_EXTS,
    params=_wm_param_set(),
    run=_run_word_watermark,
))

register(Feature(
    id="word_watermark_remove",
    name="删除 Word 水印",
    category=CATEGORY,
    desc="批量删除 Word 文件中的水印：移除页眉/页脚中的 VML 艺术字水印节点"
         "（Word 自带水印与同类工具产物）；图片型水印请配合「删除 Word 页眉页脚」处理。",
    input_mode=MODE_FILES,
    accepted_exts=_WORD_EXTS,
    params=[],
    run=_run_word_watermark_remove,
))

register(Feature(
    id="excel_watermark",
    name="添加 Excel 水印",
    category=CATEGORY,
    desc="批量给 Excel 文件添加文字或图片水印（以工作表背景图呈现，屏幕可见；"
         "openpyxl 无原生水印/背景 API，走 OOXML 包级操作；背景图不随打印输出）。",
    input_mode=MODE_FILES,
    accepted_exts=_EXCEL_EXTS,
    params=_wm_param_set(),
    run=_run_excel_watermark,
))

register(Feature(
    id="excel_background_image",
    name="删除或修改 Excel 背景图片",
    category=CATEGORY,
    desc="批量给 Excel 添加背景图片，或删除已有背景图片（OOXML 包级操作；"
         "删除时 media 图片文件保留，避免误删共用水印资源）。",
    input_mode=MODE_FILES,
    accepted_exts=_EXCEL_EXTS,
    params=[
        Param("action", "操作", PARAM_CHOICE, "add",
              options=[("add", "添加背景图片"), ("remove", "删除背景图片")]),
        Param("bg_image", "背景图片", PARAM_FILE, "", help="操作=添加 时使用"),
    ],
    run=_run_excel_background,
))

register(Feature(
    id="ppt_watermark",
    name="添加 PPT 水印",
    category=CATEGORY,
    desc="批量给 PPT 文件添加文字或图片水印：写入幻灯片母版（随版式显示到全部"
         "幻灯片）；文字透明度 python-pptx 不支持，用浅色字体模拟。",
    input_mode=MODE_FILES,
    accepted_exts=_PPT_EXTS,
    params=_wm_param_set(),
    run=_run_ppt_watermark,
))

register(Feature(
    id="pdf_watermark",
    name="添加 PDF 水印",
    category=CATEGORY,
    desc="批量给 PDF 文件添加文字或图片水印：Pillow 渲染透明水印层（平铺或单枚"
         "居中，可旋转调透明度），pymupdf 逐页叠加；加密 PDF 跳过。",
    input_mode=MODE_FILES,
    accepted_exts=_PDF_EXTS,
    params=_wm_param_set(),
    run=_run_pdf_watermark,
))

register(Feature(
    id="pdf_watermark_remove",
    name="删除 PDF 水印",
    category=CATEGORY,
    desc="尽力而为删除 PDF 水印：提供水印文字时按文字搜索并抹除（不影响其下图片）；"
         "可选删除整页大图。图形/轮廓化艺术字水印无法定位，可能残留（如实标注）。",
    input_mode=MODE_FILES,
    accepted_exts=_PDF_EXTS,
    params=[
        Param("text", "水印文字（空=仅整页图片模式）", PARAM_TEXT, ""),
        Param("remove_full_page_images", "删除整页大图（谨慎：扫描件会误删）",
              PARAM_BOOL, False),
    ],
    run=_run_pdf_watermark_remove,
))

register(Feature(
    id="image_watermark",
    name="图片添加水印",
    category=CATEGORY,
    desc="批量给图片文件添加文字或图片水印：平铺或单枚居中，可旋转、调透明度"
         "与颜色；动态图（GIF 多帧）跳过。",
    input_mode=MODE_FILES,
    accepted_exts=_IMAGE_EXTS,
    params=_wm_param_set(),
    run=_run_image_watermark,
))

register(Feature(
    id="document_image_watermark",
    name="文档中的图片添加水印",
    category=CATEGORY,
    desc="批量给 Word、Excel、PPT 和 PDF 中的内嵌图片添加文字或图片水印：Office "
         "解包 media 位图逐张处理回写，PDF 用 pymupdf 提取→处理→替换；水印大小"
         "按图片短边比例自适应。",
    input_mode=MODE_FILES,
    accepted_exts=DOC_IMAGE_EXTS,
    params=_wm_param_set(scale_param=True),
    run=_run_document_image_watermark,
))
