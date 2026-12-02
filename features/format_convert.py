"""B4「格式转换」族 —— 13 个功能（对标 wodeabc /FORMAT_CONVERT_TAB）。

技术路线（总方案 §2 B4 已定）：
- 主通道 LibreOffice headless（Word/Excel/PPT/文本/HTML/Markdown → 各目标格式）：
  soffice 为外部进程，同机多实例会抢 profile —— 每任务独立临时
  -env:UserInstallation，进程级锁串行执行，超时杀进程。
  LibreOffice 不是 Python 包：运行时检测 soffice（PATH + 常见安装路径），
  检测不到时执行给明确报错 + 下载指引，绝不静默假装成功。
- PyMuPDF 通道：PDF→txt/png/jpg、XPS→PDF。
- svglib+reportlab：SVG→PDF（纯 Python 软渲染，PNG/JPG/BMP 再经 PyMuPDF 栅格化）。
- ezdxf（+ 内置 PyMuPDF 渲染后端）：DXF→PDF/PNG；DWG 输入为专有格式 → 如实报错。
- JSON→思维导图：输出自包含 HTML（纯手写折叠树，零 JS 依赖，可离线打开）。

受限项如实标注（诚实边界，总方案 §0.5）：
- OFD→PDF：无成熟开源 Python 方案 → 整个功能 status="planned"。
- DWG/DWF 输入、Word→xlsx、Excel→docx/svg/json、PPT→xps、PDF→doc/docx/epub/pptx/xps、
  图片→psd：目标格式登记在 PLANNED_TARGETS，UI 选项标注「规划中」、执行入口拦截。
"""

import html as _html
import inspect
import json as _json
import os
import re
import shutil
import subprocess
import tempfile
import threading

from features.registry import (
    Feature, Param, register,
    MODE_FILES,
    PARAM_TEXT, PARAM_INT, PARAM_CHOICE,
)
from features.content_common import RunUndo, read_text

CATEGORY = "格式转换"

# ════════ LibreOffice 检测与串行转换队列 ════════

LO_SITE = "https://www.libreoffice.org/download/"
_LO_HINT = ("未检测到 LibreOffice：本转换依赖 LibreOffice headless。"
            "请到 %s 下载安装（或把 soffice 所在目录加入 PATH）后重试。" % LO_SITE)

_SOFFICE_CANDIDATES = [
    r"C:\Program Files\LibreOffice\program\soffice.exe",
    r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
    "/usr/bin/soffice",
    "/usr/local/bin/soffice",
    "/opt/libreoffice/program/soffice",
    "/Applications/LibreOffice.app/Contents/MacOS/soffice",
]

_soffice_path = None      # ""=已探测但没找到，None=未探测
_LO_LOCK = threading.Lock()


def find_soffice(refresh=False):
    """探测 soffice 可执行文件；找到返回路径，否则 None。"""
    global _soffice_path
    if refresh or _soffice_path is None:
        exe = shutil.which("soffice")
        if not exe:
            for cand in _SOFFICE_CANDIDATES:
                if os.path.isfile(cand):
                    exe = cand
                    break
        _soffice_path = exe or ""
    return _soffice_path or None


class LOError(RuntimeError):
    pass


# 特殊 filter：PDF/A-1（convert-to 的 JSON filter 选项语法需 LibreOffice 7.4+）、
# html/txt/docx 源的 docx 导出（Writer/Web 模块下裸 docx 无导出 filter，须指名）、
# Calc 的 txt 导出（键为 (feature_id, target)，仅作用于 Excel 源）
_LO_FILTER_SPEC = {
    "pdfa": 'pdf:draw_pdf_Export:{"SelectPdfVersion":{"type":"long","value":1}}',
    "docx": "docx:MS Word 2007 XML",
    "pptx": "pptx:Impress MS PowerPoint 2007 XML",
    ("conv_excel", "txt"): "txt:Text - txt - csv (StarCalc)",
}


def soffice_convert(src, target, out_dir, timeout=180, fid=None):
    """单文件 soffice headless 转换；产物写入 out_dir（文件名=源 stem.目标扩展名）。

    每次调用使用独立的临时 UserInstallation profile，进程级锁串行执行，
    超时杀进程；失败抛 LOError。fid 用于取该功能的专属 filter 覆盖。
    """
    exe = find_soffice()
    if not exe:
        raise LOError(_LO_HINT)
    spec = _LO_FILTER_SPEC.get((fid, target), _LO_FILTER_SPEC.get(target, target))
    profile = tempfile.mkdtemp(prefix="efe_lo_")
    if os.name == "nt":
        prof_url = "file:///" + profile.replace("\\", "/")
    else:
        prof_url = "file://" + profile
    cmd = [exe, "-env:UserInstallation=%s" % prof_url,
           "--headless", "--norestore",
           "--convert-to", spec, "--outdir", out_dir, src]
    with _LO_LOCK:
        try:
            flags = 0x08000000 if os.name == "nt" else 0  # CREATE_NO_WINDOW
            proc = subprocess.Popen(cmd, stdout=subprocess.DEVNULL,
                                    stderr=subprocess.PIPE, creationflags=flags)
            try:
                _, err = proc.communicate(timeout=timeout)
            except subprocess.TimeoutExpired:
                proc.kill()
                proc.communicate()
                raise LOError("LibreOffice 转换超时（>%d 秒，已终止进程）" % timeout)
            if proc.returncode != 0:
                raise LOError("LibreOffice 转换失败（退出码 %d）：%s"
                              % (proc.returncode, (err or b"").decode("utf-8", "replace")[:300]))
        finally:
            shutil.rmtree(profile, ignore_errors=True)


# ════════ 规划中目标格式（诚实边界） ════════

PLANNED_TARGETS = {
    ("conv_word", "xlsx"): "LibreOffice Writer 无法导出 Excel 格式，无成熟开源方案",
    ("conv_excel", "docx"): "LibreOffice Calc 无法导出 Word 格式",
    ("conv_excel", "svg"): "Calc 无 SVG 导出通道",
    ("conv_excel", "json"): "无成熟开源直接转换方案",
    ("conv_ppt", "xps"): "LibreOffice 无 XPS 导出",
    ("conv_pdf", "doc"): "LibreOffice 将 PDF 作为矢量绘图导入，无法另存为文档格式",
    ("conv_pdf", "docx"): "LibreOffice 将 PDF 作为矢量绘图导入，无法另存为文档格式",
    ("conv_pdf", "epub"): "LibreOffice 将 PDF 作为矢量绘图导入，无法另存为电子书格式",
    ("conv_pdf", "pptx"): "LibreOffice 将 PDF 作为矢量绘图导入，无法另存为演示文稿",
    ("conv_pdf", "xps"): "无开源 XPS 写入器",
    ("conv_image", "psd"): "Pillow 仅支持读取 PSD，不支持写入",
    ("conv_cad", "dwg"): "DWG 为专有二进制格式，无开源解析器",
    ("conv_cad", "dwf"): "DWF 为专有格式，无开源解析器",
}

# 走 LibreOffice 的目标格式（其余 ready 目标走各原生通道）
_LO_READY = {
    "conv_word": {"doc", "docx", "epub", "html", "pdf", "txt"},
    "conv_excel": {"csv", "html", "pdf", "txt", "xlsx", "ods"},
    "conv_ppt": {"pdf", "html", "ppt", "pptx"},
    "conv_pdf": {"pdfa"},
    "conv_text": {"docx", "pdf"},
    "conv_html": {"txt", "docx", "pdf"},
    "conv_markdown": {"docx", "pdf"},   # md→html 目标走本地 markdown 库，不经 LO
}


def _target_param(opts, help_text=""):
    return Param("target", "目标格式", PARAM_CHOICE, opts[0][0],
                 options=opts, help=help_text)


# ════════ 通用执行骨架 ════════

def _guard_ext(ctx, exts):
    """跳过不支持的源文件（直接收窄 ctx.paths）。"""
    allowed = {e.lower() for e in exts}
    for p in list(ctx.paths):
        if os.path.splitext(p)[1].lower() not in allowed:
            ctx.skip(p, "不支持的源文件类型")
            ctx.paths.remove(p)


def _dest_path(src, new_name):
    """在源文件目录里生成不重名的目标路径（同前批 unique_rename 语义）。"""
    folder = os.path.dirname(src)
    candidate = os.path.join(folder, new_name)
    if candidate == src:
        return candidate
    stem, ext = os.path.splitext(new_name)
    n = 1
    while os.path.exists(candidate):
        candidate = os.path.join(folder, "%s(%d)%s" % (stem, n, ext))
        n += 1
    return candidate


def _relocate(ctx, undo, src, tmp_dir, produced, rename_map=None):
    """把临时目录里的产物搬到源文件旁边并登记撤销账本。返回描述串。"""
    finals = []
    for name in produced:
        src_path = os.path.join(tmp_dir, name)
        if not os.path.isfile(src_path):
            continue
        final_name = rename_map(name) if rename_map else name
        final = _dest_path(src, final_name)
        shutil.move(src_path, final)
        undo.created(final)
        finals.append(os.path.basename(final))
    shown = ", ".join(finals[:3])
    if len(finals) > 3:
        shown += " 等 %d 个文件" % len(finals)
    return ("→ " + shown) if shown else "完成"


def _reject_planned(ctx, fid, target):
    reason = PLANNED_TARGETS.get((fid, target))
    if reason:
        for p in ctx.paths:
            ctx.fail(p, "目标格式「%s」规划中：%s" % (target, reason))
        return True
    return False


def _run_lo_batch(ctx, target, transform=None):
    """LibreOffice 通道逐文件转换。

    transform(path, tmp_dir) -> 交给 LO 的源文件路径（如 md→临时 html）。
    每文件：独立临时 out_dir 收产物 → 搬到源文件旁（防覆盖、防同名冲突）。
    """
    if not ctx.paths:
        return
    if not find_soffice():
        for p in ctx.paths:
            ctx.fail(p, _LO_HINT)
        return
    undo = RunUndo(ctx, ctx.params.get("_op_desc", CATEGORY))
    for path in list(ctx.paths):
        ctx.check_cancel()
        out_dir = tempfile.mkdtemp(prefix="efe_conv_")
        try:
            lo_src = path
            if transform is not None:
                lo_src = transform(path, out_dir)
            soffice_convert(lo_src, target, out_dir, fid=ctx.params.get("_fid"))
            lo_stem = os.path.splitext(os.path.basename(lo_src))[0]
            names = [n for n in os.listdir(out_dir)
                     if os.path.isfile(os.path.join(out_dir, n))]
            if transform is not None:
                names = [n for n in names if n != os.path.basename(lo_src)]
            mains = [n for n in names if os.path.splitext(n)[0] == lo_stem]
            extras = [n for n in names if n not in mains]
            if not mains and not extras:
                raise LOError("LibreOffice 未生成输出文件")
            orig_stem = os.path.splitext(os.path.basename(path))[0]
            suffix = "_pdfa" if target == "pdfa" else ""

            def _rename(name):
                if name in mains:
                    stem, ext = os.path.splitext(name)
                    return orig_stem + suffix + (ext or ("." + target if target != "pdfa" else ".pdf"))
                return name

            detail = _relocate(ctx, undo, path, out_dir, mains + extras, rename_map=_rename)
            ctx.ok(path, "已转换 %s" % detail)
        except Exception as e:
            ctx.fail(path, "%s" % e)
        finally:
            shutil.rmtree(out_dir, ignore_errors=True)
    undo.finalize()


def _dispatch(ctx, fid, native=None, lo_ready=None, lo_transform=None):
    """统一入口：源类型守卫 → 规划中拦截 → 原生通道 → LibreOffice 通道。"""
    ctx.params["_fid"] = fid
    _guard_ext(ctx, ACCEPTED_EXTS[fid])
    if not ctx.paths:
        return
    target = str(ctx.params.get("target", "") or "").strip().lower()
    if _reject_planned(ctx, fid, target):
        return
    if native and target in native:
        native[target](ctx)
        return
    if lo_ready and target in lo_ready:
        _run_lo_batch(ctx, target, transform=lo_transform)
        return
    for p in ctx.paths:
        ctx.fail(p, "不支持的目标格式: %s" % target)


def _run_native_batch(ctx, build, desc="已转换"):
    """原生通道骨架：build(path, tmp_dir) -> [产物文件名]，异常报失败。"""
    undo = RunUndo(ctx, ctx.params.get("_op_desc", CATEGORY))
    for path in list(ctx.paths):
        ctx.check_cancel()
        tmp_dir = tempfile.mkdtemp(prefix="efe_conv_")
        try:
            produced = build(path, tmp_dir)
            if not produced:
                raise RuntimeError("未生成输出文件")
            detail = _relocate(ctx, undo, path, tmp_dir, produced)
            ctx.ok(path, "%s %s" % (desc, detail))
        except Exception as e:
            ctx.fail(path, "%s" % e)
        finally:
            shutil.rmtree(tmp_dir, ignore_errors=True)
    undo.finalize()


ACCEPTED_EXTS = {}   # fid -> accepted_exts，注册时填充（供 _run_lo_batch 守卫）

# ════════ PyMuPDF 通道 ════════

def _get_fitz():
    try:
        import pymupdf as fitz
    except ImportError:
        import fitz
    return fitz


def _pdf_to_text(path, tmp_dir):
    fitz = _get_fitz()
    out = os.path.basename(path)
    doc = fitz.open(path)
    try:
        text = "\n".join(page.get_text() for page in doc)
    finally:
        doc.close()
    name = os.path.splitext(out)[0] + ".txt"
    with open(os.path.join(tmp_dir, name), "w", encoding="utf-8") as f:
        f.write(text)
    return [name]


def _pdf_to_images(path, tmp_dir, ext, dpi):
    fitz = _get_fitz()
    stem = os.path.splitext(os.path.basename(path))[0]
    doc = fitz.open(path)
    produced = []
    try:
        for i, page in enumerate(doc, 1):
            pix = page.get_pixmap(dpi=dpi)
            png_path = os.path.join(tmp_dir, "_p%d.png" % i)
            pix.save(png_path)
            if ext == "png":
                final = "%s_%d.png" % (stem, i)
                shutil.move(png_path, os.path.join(tmp_dir, final))
                produced.append(final)
                continue
            from PIL import Image
            img = Image.open(png_path)
            if ext == "jpg" and img.mode in ("RGBA", "P", "LA"):
                img = img.convert("RGB")
            final = "%s_%d.%s" % (stem, i, ext)
            img.save(os.path.join(tmp_dir, final))
            produced.append(final)
            img.close()
            os.remove(png_path)
    finally:
        doc.close()
    return produced


def _xps_to_pdf(path, tmp_dir):
    fitz = _get_fitz()
    doc = fitz.open(path)
    try:
        pdf_bytes = doc.convert_to_pdf()
    finally:
        doc.close()
    name = os.path.splitext(os.path.basename(path))[0] + ".pdf"
    with open(os.path.join(tmp_dir, name), "wb") as f:
        f.write(pdf_bytes)
    return [name]


# ════════ SVG 通道（svglib + reportlab + PyMuPDF 栅格化） ════════

def _svg_pdf_bytes(path):
    """svglib 解析 + reportlab 软渲染 → PDF 字节；解析失败抛 RuntimeError。"""
    from svglib.svglib import svg2rlg
    from reportlab.graphics import renderPDF
    drawing = svg2rlg(path)
    if drawing is None:
        raise RuntimeError("SVG 解析失败（svglib 不支持该文件）")
    return renderPDF.drawToString(drawing)


def _svg_to_pdf(path, tmp_dir):
    name = os.path.splitext(os.path.basename(path))[0] + ".pdf"
    with open(os.path.join(tmp_dir, name), "wb") as f:
        f.write(_svg_pdf_bytes(path))
    return [name]


def fitz_open_pdf_bytes(pdf_bytes):
    fitz = _get_fitz()
    return fitz.open(stream=pdf_bytes, filetype="pdf")


def _svg_raster(path, tmp_dir, ext, dpi):
    doc = fitz_open_pdf_bytes(_svg_pdf_bytes(path))
    produced = []
    try:
        for i, page in enumerate(doc, 1):
            pix = page.get_pixmap(dpi=dpi)
            png_path = os.path.join(tmp_dir, "_p%d.png" % i)
            pix.save(png_path)
            if ext == "png":
                final = "%s_%d.png" % (os.path.splitext(os.path.basename(path))[0], i)
                shutil.move(png_path, os.path.join(tmp_dir, final))
                produced.append(final)
                continue
            from PIL import Image
            img = Image.open(png_path)
            if ext in ("jpg", "bmp") and img.mode not in ("RGB",):
                img = img.convert("RGB")
            final = "%s_%d.%s" % (os.path.splitext(os.path.basename(path))[0], i, ext)
            img.save(os.path.join(tmp_dir, final))
            produced.append(final)
            img.close()
            os.remove(png_path)
    finally:
        doc.close()
    return produced


def _svg_to_embedded(path, tmp_dir, kind):
    """SVG→docx/pptx：栅格化 PNG 后整页嵌入（python-docx / python-pptx）。"""
    doc = fitz_open_pdf_bytes(_svg_pdf_bytes(path))
    try:
        pix = doc[0].get_pixmap(dpi=150)
        png_path = os.path.join(tmp_dir, "_embed.png")
        pix.save(png_path)
    finally:
        doc.close()
    stem = os.path.splitext(os.path.basename(path))[0]
    if kind == "docx":
        from docx import Document
        d = Document()
        d.add_picture(png_path)
        name = stem + ".docx"
        d.save(os.path.join(tmp_dir, name))
        return [name]
    from pptx import Presentation
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[6])   # 空白版式
    slide.shapes.add_picture(png_path, 0, 0, width=prs.slide_width)
    name = stem + ".pptx"
    prs.save(os.path.join(tmp_dir, name))
    return [name]


# ════════ CAD 通道（ezdxf + PyMuPDF 渲染后端） ════════

def _dxf_pdf_bytes(path):
    from ezdxf import recover  # 惰性模块，须显式 import（hasattr 会误判不存在）
    from ezdxf.addons.drawing import RenderContext, Frontend
    from ezdxf.addons.drawing.pymupdf import PyMuPdfBackend
    _shim_pymupdf_camelcase()  # ezdxf 1.1.x（py3.8 钉）调 pymupdf 旧 camelCase API
    doc, _auditor = recover.readfile(path)
    backend = PyMuPdfBackend()
    Frontend(RenderContext(doc), backend).draw_layout(doc.modelspace())
    # ezdxf>=1.1 的 get_pdf_bytes(layout.Page)
    if "page" in inspect.signature(backend.get_pdf_bytes).parameters:
        from ezdxf.addons.drawing.layout import Page
        return backend.get_pdf_bytes(Page.from_dxf_layout(doc.modelspace()))
    return backend.get_pdf_bytes()


def _shim_pymupdf_camelcase():
    """ezdxf 1.1.x 的 PyMuPdfBackend 调 pymupdf 旧 camelCase 方法（drawRect 等），
    pymupdf>=1.22 已改蛇形名且删除别名 —— 给 utils.Shape 补别名（幂等）。"""
    try:
        from pymupdf.utils import Shape
    except ImportError:
        return
    for old, new in [("drawRect", "draw_rect"), ("drawLine", "draw_line"),
                     ("drawCircle", "draw_circle"), ("drawOval", "draw_oval"),
                     ("drawCurve", "draw_curve"), ("drawPolyline", "draw_polyline"),
                     ("drawBezier", "draw_bezier"), ("drawQuad", "draw_quad")]:
        if not hasattr(Shape, old) and hasattr(Shape, new):
            setattr(Shape, old, getattr(Shape, new))


def _dxf_convert(path, tmp_dir, ext, dpi):
    stem = os.path.splitext(os.path.basename(path))[0]
    pdf_doc = fitz_open_pdf_bytes(_dxf_pdf_bytes(path))
    produced = []
    try:
        if ext == "pdf":
            name = stem + ".pdf"
            with open(os.path.join(tmp_dir, name), "wb") as f:
                f.write(pdf_doc.tobytes())
            produced.append(name)
        else:
            pix = pdf_doc[0].get_pixmap(dpi=dpi)
            png_path = os.path.join(tmp_dir, "_p.png")
            pix.save(png_path)
            if ext == "png":
                name = stem + ".png"
                shutil.move(png_path, os.path.join(tmp_dir, name))
                produced.append(name)
            else:
                from PIL import Image
                img = Image.open(png_path).convert("RGB")
                name = stem + "." + ext
                img.save(os.path.join(tmp_dir, name))
                produced.append(name)
                img.close()
                os.remove(png_path)
    finally:
        pdf_doc.close()
    return produced


# ════════ JSON 通道（思维导图 HTML + xlsx 展开） ════════

_MINDMAP_TMPL = """<!DOCTYPE html>
<html lang="zh"><head><meta charset="utf-8">
<title>%(title)s - JSON 思维导图</title>
<style>
 body{font-family:"Microsoft YaHei",Segoe UI,sans-serif;margin:24px;color:#1f2933;background:#fafbfc}
 h1{font-size:20px}
 details{margin-left:0}
 details details{margin-left:1.2em}
 summary{cursor:pointer;font-weight:600;padding:2px 4px;border-radius:4px}
 summary:hover{background:#eef2f7}
 ul{list-style:none;margin:2px 0 4px 0;padding-left:1.2em;border-left:2px solid #d5dbe3}
 li{margin:2px 0}
 .key{color:#0b57a4;font-weight:600}
 .val{color:#1a7f37;margin-left:8px;word-break:break-all}
 .meta{color:#8a94a6;font-weight:400;font-size:.85em;margin-left:6px}
 .leaf{padding-left:4px}
</style></head><body>
<h1>%(title)s</h1>
%(tree)s
</body></html>
"""


def _mindmap_node(key, value):
    key = _html.escape(str(key))
    if isinstance(value, dict) and value:
        kids = "".join(_mindmap_node(str(k), v) for k, v in value.items())
        return ("<details open><summary><span class='key'>%s</span>"
                "<span class='meta'>{%d 项}</span></summary><ul>%s</ul></details>"
                % (key, len(value), kids))
    if isinstance(value, (list, tuple)) and value:
        kids = "".join(_mindmap_node("[%d]" % i, v) for i, v in enumerate(value))
        return ("<details open><summary><span class='key'>%s</span>"
                "<span class='meta'>[%d 项]</span></summary><ul>%s</ul></details>"
                % (key, len(value), kids))
    scalar = "" if value is None else _html.escape(_json.dumps(value, ensure_ascii=False)
                                                 if isinstance(value, str) else str(value))
    return "<li class='leaf'><span class='key'>%s</span><span class='val'>%s</span></li>" % (key, scalar)


def _json_mindmap(path, tmp_dir):
    with open(path, "rb") as f:
        data = _json.loads(f.read().decode("utf-8-sig"))
    stem = os.path.splitext(os.path.basename(path))[0]
    tree = _mindmap_node("root", data)
    name = stem + "_mindmap.html"
    with open(os.path.join(tmp_dir, name), "w", encoding="utf-8") as f:
        f.write(_MINDMAP_TMPL % {"title": _html.escape(stem), "tree": tree})
    return [name]


def _flatten_json(data, prefix=""):
    rows = []
    if isinstance(data, dict):
        for k, v in data.items():
            rows.extend(_flatten_json(v, "%s.%s" % (prefix, k) if prefix else str(k)))
    elif isinstance(data, (list, tuple)):
        for i, v in enumerate(data):
            rows.extend(_flatten_json(v, "%s[%d]" % (prefix, i)))
    else:
        rows.append((prefix, "" if data is None else data))
    return rows


def _json_to_xlsx(path, tmp_dir):
    from openpyxl import Workbook
    with open(path, "rb") as f:
        data = _json.loads(f.read().decode("utf-8-sig"))
    wb = Workbook()
    ws = wb.active
    ws.title = "JSON"
    ws.append(["路径", "值"])
    for k, v in _flatten_json(data):
        ws.append([k, v if isinstance(v, (int, float, str)) else str(v)])
    name = os.path.splitext(os.path.basename(path))[0] + ".xlsx"
    wb.save(os.path.join(tmp_dir, name))
    return [name]


# ════════ 文本通道（txt→xlsx 原生） ════════

def _text_to_xlsx(path, tmp_dir, encoding="auto", delimiter=""):
    from openpyxl import Workbook
    text, _enc = read_text(path, encoding)
    wb = Workbook()
    ws = wb.active
    ws.title = "文本"
    for line in text.splitlines():
        ws.append(line.split(delimiter) if delimiter else [line])
    name = os.path.splitext(os.path.basename(path))[0] + ".xlsx"
    wb.save(os.path.join(tmp_dir, name))
    return [name]


# ════════ Word→Markdown / Markdown→HTML（原生基础转换） ════════

def _docx_to_markdown(path, tmp_dir):
    from docx import Document
    doc = Document(path)
    lines = []
    for para in doc.paragraphs:
        text = ""
        for run in para.runs:
            t = run.text or ""
            if not t:
                continue
            if run.bold:
                t = "**%s**" % t.strip("**") if t.strip() else t
            if run.italic:
                t = "*%s*" % t.strip("*") if t.strip() else t
            text += t
        style = (para.style.name or "") if para.style is not None else ""
        m = re.match(r"Heading (\d+)", style)
        if m and text.strip():
            lines.append("#" * int(m.group(1)) + " " + text.strip())
        elif text.strip():
            lines.append(text.strip())
    name = os.path.splitext(os.path.basename(path))[0] + ".md"
    with open(os.path.join(tmp_dir, name), "w", encoding="utf-8") as f:
        f.write("\n\n".join(lines) + "\n")
    return [name]


def _md_to_html(path, tmp_dir):
    import markdown as _md
    text, _enc = read_text(path, "auto")
    body = _md.markdown(text, extensions=["tables", "fenced_code"])
    name = os.path.splitext(os.path.basename(path))[0] + ".html"
    with open(os.path.join(tmp_dir, name), "w", encoding="utf-8") as f:
        f.write("<!DOCTYPE html><html><head><meta charset='utf-8'>"
                "<title>%s</title></head><body>%s</body></html>"
                % (_html.escape(os.path.basename(path)), body))
    return [name]


def _md_transform(path, tmp_dir):
    """md→临时 html（供 LibreOffice 转 docx/pdf）。"""
    import markdown as _md
    text, _enc = read_text(path, "auto")
    body = _md.markdown(text, extensions=["tables", "fenced_code"])
    name = "__md__.html"
    with open(os.path.join(tmp_dir, name), "w", encoding="utf-8") as f:
        f.write("<!DOCTYPE html><html><head><meta charset='utf-8'></head>"
                "<body>%s</body></html>" % body)
    return os.path.join(tmp_dir, name)


# ════════ 图片通道（Pillow） ════════

_PIL_FORMAT = {
    "bmp": ("BMP", {}), "jpg": ("JPEG", {"quality": 95}),
    "png": ("PNG", {}), "webp": ("WEBP", {"quality": 90}),
    "tiff": ("TIFF", {}), "gif": ("GIF", {}), "ico": ("ICO", {}),
}


def _image_build(path, tmp_dir, target):
    from PIL import Image
    img = Image.open(path)
    img.load()
    if target == "jpg" and img.mode not in ("RGB", "L"):
        rgba = img.convert("RGBA")
        bg = Image.new("RGB", rgba.size, (255, 255, 255))
        bg.paste(rgba, mask=rgba.split()[-1])
        img = bg
    if target == "ico" and max(img.size) > 256:
        img.thumbnail((256, 256))
    fmt, kw = _PIL_FORMAT[target]
    name = os.path.splitext(os.path.basename(path))[0] + "." + target
    img.save(os.path.join(tmp_dir, name), fmt, **kw)
    return [name]


# ════════ 13 个功能注册 ════════

def _fid_of(exts, fid):
    ACCEPTED_EXTS[fid] = exts
    return exts


_DPI = Param("dpi", "栅格化 DPI", PARAM_INT, 150, help="png/jpg 输出的分辨率（72=原始大小）")
_ENC = Param("encoding", "编码", PARAM_CHOICE, "auto",
             options=[("auto", "自动(chardet)"), ("utf-8", "UTF-8"), ("gbk", "GBK"),
                      ("utf-16", "UTF-16")],
             help="文本/Markdown/JSON 源文件读取编码")

# 1. Word → 其它格式
register(Feature(
    id="conv_word",
    name="Word 转换为其它格式",
    category=CATEGORY,
    desc="将 Word 文件转换为 doc、docx、epub、html、pdf、txt（LibreOffice headless）"
         "与 md（内置基础转换）。需要本机安装 LibreOffice：%s" % LO_SITE,
    input_mode=MODE_FILES,
    accepted_exts=_fid_of([".doc", ".docx"], "conv_word"),
    params=[_target_param([
        ("pdf", "pdf"), ("docx", "docx"), ("doc", "doc"),
        ("html", "html"), ("epub", "epub"), ("txt", "txt"), ("md", "md"),
        ("xlsx", "xlsx（规划中）"),
    ], "doc/docx/epub/html/pdf/txt 走 LibreOffice；md 为内置基础转换（标题/段落/粗斜体）")],
    run=lambda ctx: _dispatch(
        ctx, "conv_word",
        native={"md": lambda c: _run_native_batch(c, lambda p, t: _docx_to_markdown(p, t),
                                                  "已转换")},
        lo_ready=_LO_READY["conv_word"]),
))

# 2. Excel → 其它格式
register(Feature(
    id="conv_excel",
    name="Excel 转换为其它格式",
    category=CATEGORY,
    desc="将 Excel 文件转换为 pdf、html、csv、txt、xlsx、ods（LibreOffice headless）。"
         "需要本机安装 LibreOffice：%s" % LO_SITE,
    input_mode=MODE_FILES,
    accepted_exts=_fid_of([".xls", ".xlsx"], "conv_excel"),
    params=[_target_param([
        ("pdf", "pdf"), ("html", "html"), ("csv", "csv"), ("txt", "txt"),
        ("xlsx", "xlsx"), ("ods", "ods"),
        ("docx", "docx（规划中）"), ("svg", "svg（规划中）"), ("json", "json（规划中）"),
    ])],
    run=lambda ctx: _dispatch(ctx, "conv_excel", lo_ready=_LO_READY["conv_excel"]),
))

# 3. PPT → 其它格式
register(Feature(
    id="conv_ppt",
    name="PPT 转换为其它格式",
    category=CATEGORY,
    desc="将 PPT 文件转换为 pdf、html、ppt、pptx（LibreOffice headless）。"
         "需要本机安装 LibreOffice：%s" % LO_SITE,
    input_mode=MODE_FILES,
    accepted_exts=_fid_of([".ppt", ".pptx"], "conv_ppt"),
    params=[_target_param([
        ("pdf", "pdf"), ("html", "html"), ("ppt", "ppt"), ("pptx", "pptx"),
        ("xps", "xps（规划中）"),
    ])],
    run=lambda ctx: _dispatch(ctx, "conv_ppt", lo_ready=_LO_READY["conv_ppt"]),
))

# 4. PDF → 其它格式
register(Feature(
    id="conv_pdf",
    name="PDF 转换为其它格式",
    category=CATEGORY,
    desc="PDF→txt（提取文本）/png/jpg（逐页图片，PyMuPDF）、PDF/A-1（LibreOffice）。"
         "需要本机安装 LibreOffice（仅 PDF/A 目标）：%s" % LO_SITE,
    input_mode=MODE_FILES,
    accepted_exts=_fid_of([".pdf"], "conv_pdf"),
    params=[
        _target_param([
            ("txt", "txt（提取文本）"), ("png", "png（逐页图片）"), ("jpg", "jpg（逐页图片）"),
            ("pdfa", "PDF/A-1"),
            ("doc", "doc（规划中）"), ("docx", "docx（规划中）"),
            ("epub", "epub（规划中）"), ("pptx", "pptx（规划中）"), ("xps", "xps（规划中）"),
        ]),
        _DPI,
    ],
    run=lambda ctx: _dispatch(ctx, "conv_pdf", native={
        "txt": lambda c: _run_native_batch(c, lambda p, t: _pdf_to_text(p, t), "已转换"),
        "png": lambda c: _run_native_batch(
            c, lambda p, t: _pdf_to_images(p, t, "png", int(c.params.get("dpi") or 150)),
            "已转换"),
        "jpg": lambda c: _run_native_batch(
            c, lambda p, t: _pdf_to_images(p, t, "jpg", int(c.params.get("dpi") or 150)),
            "已转换"),
    }, lo_ready=_LO_READY["conv_pdf"]),
))

# 5. OFD → 其它格式（整体规划中）
def _run_planned_ofd(ctx):
    for p in ctx.paths:
        ctx.fail(p, "规划中：OFD→PDF 无成熟开源 Python 方案（需专用 OFD 解析库），"
                    "启用前不执行转换")


register(Feature(
    id="conv_ofd",
    name="OFD 转换为其它格式",
    category=CATEGORY,
    desc="规划中：OFD→PDF 暂无成熟开源 Python 方案（OFD 为国标版式文档，"
         "需专用解析库）；待引入开源方案后启用。",
    input_mode=MODE_FILES,
    accepted_exts=_fid_of([".ofd"], "conv_ofd"),
    params=[],
    run=_run_planned_ofd,
    status="planned",
))

# 6. XPS → PDF（PyMuPDF/MuPDF 原生支持 XPS）
register(Feature(
    id="conv_xps",
    name="XPS 转换为其它格式",
    category=CATEGORY,
    desc="批量将 XPS 文件转换为 PDF（MuPDF 原生解析，无需 LibreOffice）。",
    input_mode=MODE_FILES,
    accepted_exts=_fid_of([".xps"], "conv_xps"),
    params=[_target_param([("pdf", "pdf")])],
    run=lambda ctx: _dispatch(ctx, "conv_xps",
                              native={"pdf": lambda c: _run_native_batch(
                                  c, lambda p, t: _xps_to_pdf(p, t), "已转换")}),
))

# 7. 文本 → 其它格式
register(Feature(
    id="conv_text",
    name="文本转换为其它格式",
    category=CATEGORY,
    desc="将 txt 文件转换为 docx、pdf（LibreOffice headless）与 xlsx（内置，"
         "一行一行写入工作表）。需要本机安装 LibreOffice（docx/pdf 目标）：%s" % LO_SITE,
    input_mode=MODE_FILES,
    accepted_exts=_fid_of([".txt"], "conv_text"),
    params=[
        _target_param([("docx", "docx"), ("pdf", "pdf"), ("xlsx", "xlsx")],
                      "docx/pdf 走 LibreOffice；xlsx 为内置（每行一行）"),
        _ENC,
        Param("delimiter", "xlsx 分隔符", PARAM_TEXT, "",
              help="留空=整行写入一列；填 \\t 或 , 则按分隔符拆列"),
    ],
    run=lambda ctx: _dispatch(ctx, "conv_text", native={
        "xlsx": lambda c: _run_native_batch(
            c, lambda p, t: _text_to_xlsx(p, t, str(c.params.get("encoding") or "auto"),
                                          str(c.params.get("delimiter") or "")),
            "已转换"),
    }, lo_ready=_LO_READY["conv_text"]),
))

# 8. HTML → 其它格式
register(Feature(
    id="conv_html",
    name="HTML 转换为其它格式",
    category=CATEGORY,
    desc="批量将 html 转换为 txt、docx、pdf（LibreOffice headless）。"
         "需要本机安装 LibreOffice：%s" % LO_SITE,
    input_mode=MODE_FILES,
    accepted_exts=_fid_of([".html", ".htm"], "conv_html"),
    params=[_target_param([("txt", "txt"), ("docx", "docx"), ("pdf", "pdf")])],
    run=lambda ctx: _dispatch(ctx, "conv_html", lo_ready=_LO_READY["conv_html"]),
))

# 9. JSON → 思维导图 / xlsx（全内置，零依赖 HTML）
register(Feature(
    id="conv_json",
    name="JSON 转换为其它格式",
    category=CATEGORY,
    desc="批量将 JSON 文件转换为可视化的思维导图（自包含 HTML，可离线打开）"
         "或 xlsx（嵌套结构展开为路径+值表格）。全程内置实现，无需 LibreOffice。",
    input_mode=MODE_FILES,
    accepted_exts=_fid_of([".json"], "conv_json"),
    params=[_target_param([("mindmap_html", "思维导图 HTML"), ("xlsx", "xlsx（展开表格）")])],
    run=lambda ctx: _dispatch(ctx, "conv_json", native={
        "mindmap_html": lambda c: _run_native_batch(c, _json_mindmap, "已生成"),
        "xlsx": lambda c: _run_native_batch(c, _json_to_xlsx, "已转换"),
    }),
))

# 10. 图片 → 其它格式（Pillow）
register(Feature(
    id="conv_image",
    name="图片转换为其它格式",
    category=CATEGORY,
    desc="批量将图片转换为 bmp、jpg、png、webp、tiff、gif、ico（Pillow）。"
         "jpg 自动平铺透明背景为白色；ico 自动缩到 256px 内。",
    input_mode=MODE_FILES,
    accepted_exts=_fid_of([".png", ".jpg", ".jpeg", ".bmp", ".gif", ".webp",
                           ".tif", ".tiff"], "conv_image"),
    params=[_target_param([
        ("jpg", "jpg"), ("png", "png"), ("bmp", "bmp"), ("webp", "webp"),
        ("tiff", "tiff"), ("gif", "gif"), ("ico", "ico"),
        ("psd", "psd（规划中）"),
    ])],
    run=lambda ctx: _dispatch(ctx, "conv_image", native={
        t: (lambda tt: (lambda c: _run_native_batch(c, lambda p, td: _image_build(p, td, tt),
                                                    "已转换")))(t)
        for t in _PIL_FORMAT
    }),
))

# 11. SVG → 其它格式（svglib + reportlab + PyMuPDF）
register(Feature(
    id="conv_svg",
    name="SVG 转换为其它格式",
    category=CATEGORY,
    desc="批量将 SVG 矢量图转换为 png、jpg、bmp、pdf（svglib 渲染）与 "
         "docx、pptx（栅格后整页嵌入）。全程内置实现，无需 LibreOffice。",
    input_mode=MODE_FILES,
    accepted_exts=_fid_of([".svg"], "conv_svg"),
    params=[
        _target_param([("png", "png"), ("pdf", "pdf"), ("jpg", "jpg"),
                       ("bmp", "bmp"), ("docx", "docx"), ("pptx", "pptx")]),
        _DPI,
    ],
    run=lambda ctx: _dispatch(ctx, "conv_svg", native={
        "pdf": lambda c: _run_native_batch(c, _svg_to_pdf, "已转换"),
        "png": lambda c: _run_native_batch(
            c, lambda p, t: _svg_raster(p, t, "png", int(c.params.get("dpi") or 150)),
            "已转换"),
        "jpg": lambda c: _run_native_batch(
            c, lambda p, t: _svg_raster(p, t, "jpg", int(c.params.get("dpi") or 150)),
            "已转换"),
        "bmp": lambda c: _run_native_batch(
            c, lambda p, t: _svg_raster(p, t, "bmp", int(c.params.get("dpi") or 150)),
            "已转换"),
        "docx": lambda c: _run_native_batch(c, lambda p, t: _svg_to_embedded(p, t, "docx"),
                                            "已转换"),
        "pptx": lambda c: _run_native_batch(c, lambda p, t: _svg_to_embedded(p, t, "pptx"),
                                            "已转换"),
    }),
))

# 12. CAD → 其它格式（DXF 输入；DWG 如实规划中）
def _cad_build(ext, dpi):
    def _build(path, tmp_dir):
        if os.path.splitext(path)[1].lower() == ".dwg":
            raise RuntimeError("DWG 输入规划中：DWG 为专有二进制格式，无开源解析器；"
                               "请先用免费工具（如 ODA File Converter）转为 DXF")
        return _dxf_convert(path, tmp_dir, ext, dpi)
    return _build


register(Feature(
    id="conv_cad",
    name="CAD 转换为其它格式",
    category=CATEGORY,
    desc="批量将 DXF 转换为 pdf、png（ezdxf 渲染，无需 LibreOffice）。"
         "DWG/DWF 输入为专有格式 → 规划中，请先转为 DXF。",
    input_mode=MODE_FILES,
    accepted_exts=_fid_of([".dxf", ".dwg"], "conv_cad"),
    params=[
        _target_param([("pdf", "pdf"), ("png", "png"),
                       ("dwg", "dwg（规划中）"), ("dwf", "dwf（规划中）")]),
        _DPI,
    ],
    run=lambda ctx: _dispatch(ctx, "conv_cad", native={
        "pdf": lambda c: _run_native_batch(c, _cad_build("pdf", 0), "已转换"),
        "png": lambda c: _run_native_batch(
            c, _cad_build("png", int(c.params.get("dpi") or 150)), "已转换"),
    }),
))

# 13. Markdown → 其它格式
register(Feature(
    id="conv_markdown",
    name="Markdown 转换为其它格式",
    category=CATEGORY,
    desc="批量将 Markdown 转换为 html（内置 python-markdown）与 docx、pdf"
         "（先转 html 再经 LibreOffice）。需要本机安装 LibreOffice（docx/pdf 目标）：%s"
         % LO_SITE,
    input_mode=MODE_FILES,
    accepted_exts=_fid_of([".md", ".markdown"], "conv_markdown"),
    params=[_target_param([("html", "html"), ("docx", "docx"), ("pdf", "pdf")])],
    run=lambda ctx: _dispatch(ctx, "conv_markdown", native={
        "html": lambda c: _run_native_batch(c, _md_to_html, "已转换"),
    }, lo_ready=_LO_READY["conv_markdown"], lo_transform=_md_transform),
))
