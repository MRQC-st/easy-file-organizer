"""B2d PPT 族 —— 页眉页脚 / 空白页 / 备注 / 背景 / 图片（5 个功能）。

分发 handler（ppt_page_replace / ppt_page_insert / ppt_qr_strip）
供 content_dispatch 跨族调用。PPT 的「页」= 幻灯片。
"""

import os

from pptx import Presentation
from pptx.oxml.ns import qn

from features.registry import (
    Feature, Param, register, MODE_FILES,
    PARAM_TEXT, PARAM_INT, PARAM_BOOL, PARAM_CHOICE, PARAM_FILE,
)
from features.content_common import RunUndo, save_inplace

CATEGORY = "文件内容"
PPT_EXTS = [".pptx"]

# 幻灯片母版中属于「页眉页脚」族的占位符类型
_HF_PH_TYPES = ("ftr", "hdr", "dt", "sldNum")


def _ppt_files(ctx):
    out = []
    for p in ctx.paths:
        if os.path.isfile(p):
            out.append(p)
        else:
            from features.registry import collect_files
            out.extend(collect_files([p], recursive=False))
    return out


def _drop_slides(prs, keep_idx):
    """按索引删除幻灯片（从大到小处理，先解绑关系再移除 sldIdLst 条目）。"""
    sldIdLst = prs.slides._sldIdLst
    ids = list(sldIdLst)
    for i in sorted(keep_idx, reverse=True):
        if i >= len(ids):
            continue
        sld = ids[i]
        rId = sld.get(qn("r:id"))
        if rId:
            prs.part.drop_rel(rId)
        sldIdLst.remove(sld)


# ════════ 1. 删除 PPT 页眉页脚 ════════

def _run_remove_ppt_header_footer(ctx):
    undo = RunUndo(ctx, "删除 PPT 页眉页脚")
    changed = False
    for path in _ppt_files(ctx):
        ctx.check_cancel()
        prs = Presentation(path)
        n = 0
        for master in prs.slide_masters:
            spTree = master._element.find(qn("p:cSld"))
            if spTree is None:
                continue
            spTree = spTree.find(qn("p:spTree"))
            if spTree is None:
                continue
            for sp in list(spTree.findall(qn("p:sp"))):
                ph = sp.find(qn("p:nvSpPr") + "/" + qn("p:nvPr") + "/" + qn("p:ph"))
                if ph is None:
                    ph = sp.find(qn("p:nvSpPr") + "//" + qn("p:ph"))
                phtype = ph.get("type") if ph is not None else None
                if phtype in _HF_PH_TYPES:
                    spTree.remove(sp)
                    n += 1
        if save_inplace(ctx, undo, path, prs.save):
            changed = True
            ctx.ok(path, "删除 %d 个页眉页脚占位符" % n)
    undo.finalize(changed=changed)


register(Feature(
    id="remove_ppt_header_footer",
    name="删除 PPT 页眉页脚",
    category=CATEGORY,
    desc="批量删除 PPT 文件中的页眉与页脚（母版级页脚/日期/幻灯片编号占位符）。",
    input_mode=MODE_FILES,
    accepted_exts=PPT_EXTS,
    run=_run_remove_ppt_header_footer,
))


# ════════ 2. 删除 PPT 空白页面 ════════

def _slide_blank(slide):
    """空白页 = 无图形，或所有图形都是空文本框。"""
    from pptx.enum.shapes import MSO_SHAPE_TYPE
    for shape in slide.shapes:
        try:
            if shape.shape_type == MSO_SHAPE_TYPE.PICTURE:
                return False
            if getattr(shape, "has_table", False):
                return False
            if getattr(shape, "has_chart", False):
                return False
            if shape.has_text_frame and shape.text_frame.text.strip():
                return False
        except Exception:
            continue
    return True


def _run_remove_ppt_empty(ctx):
    undo = RunUndo(ctx, "删除 PPT 空白页")
    changed = False
    for path in _ppt_files(ctx):
        ctx.check_cancel()
        prs = Presentation(path)
        drop = [i for i, s in enumerate(prs.slides) if _slide_blank(s)]
        _drop_slides(prs, drop)
        if save_inplace(ctx, undo, path, prs.save):
            changed = True
            ctx.ok(path, "删除空白页 %d 张" % len(drop))
    undo.finalize(changed=changed)


register(Feature(
    id="remove_ppt_empty",
    name="删除 PPT 空白页面",
    category=CATEGORY,
    desc="批量删除 PPT 中空白的幻灯片页面（无图形或仅空文本框）。",
    input_mode=MODE_FILES,
    accepted_exts=PPT_EXTS,
    run=_run_remove_ppt_empty,
))


# ════════ 3. 删除 PPT 备注 ════════

def _run_remove_ppt_remark(ctx):
    undo = RunUndo(ctx, "删除 PPT 备注")
    changed = False
    for path in _ppt_files(ctx):
        ctx.check_cancel()
        prs = Presentation(path)
        n = 0
        for slide in prs.slides:
            if not slide.has_notes_slide:
                continue
            rId = None
            for rid, rel in list(slide.part.rels.items()):
                if "notesSlide" in rel.reltype:
                    rId = rid
                    break
            if rId:
                slide.part.drop_rel(rId)
                n += 1
        if save_inplace(ctx, undo, path, prs.save):
            changed = True
            ctx.ok(path, "删除 %d 张幻灯片备注" % n)
    undo.finalize(changed=changed)


register(Feature(
    id="remove_ppt_remark",
    name="删除 PPT 备注",
    category=CATEGORY,
    desc="批量删除 PPT 文件中的备注。",
    input_mode=MODE_FILES,
    accepted_exts=PPT_EXTS,
    run=_run_remove_ppt_remark,
))


# ════════ 4. 删除或修改 PPT 背景 ════════

def _run_change_ppt_background(ctx):
    mode = ctx.params.get("mode", "delete")
    color = str(ctx.params.get("color", "") or "").lstrip("#")
    image = str(ctx.params.get("image", "") or "")
    undo = RunUndo(ctx, "修改 PPT 背景")
    changed = False
    if mode == "image" and (not image or not os.path.isfile(image)):
        for path in _ppt_files(ctx):
            ctx.fail(path, "图片模式需要提供有效图片文件")
        return
    for path in _ppt_files(ctx):
        ctx.check_cancel()
        prs = Presentation(path)
        for slide in prs.slides:
            fill = slide.background.fill
            if mode == "delete":
                fill.background()
            elif mode == "color":
                if len(color) != 6:
                    ctx.fail(path, "颜色需 6 位十六进制，如 FF0000")
                    break
                from pptx.dml.color import RGBColor
                fill.solid()
                fill.fore_color.rgb = RGBColor.from_string(color)
            else:  # image
                rId, _img = slide.part.get_or_add_image_part(image)
                bg = slide.background
                bgPr = bg._element.get_or_add_bgPr()
                # 用图片 blipFill 替换当前填充
                from lxml import etree
                old = bg._element.find(qn("p:bgPr"))
                nsmap = {"a": "http://schemas.openxmlformats.org/drawingml/2006/main",
                          "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships"}
                blip_xml = ('<a:blipFill xmlns:a="%s" xmlns:r="%s">'
                             '<a:blip r:embed="%s"/>'
                             '<a:stretch><a:fillRect/></a:stretch>'
                             '</a:blipFill>') % (nsmap["a"], nsmap["r"], rId)
                blip_el = etree.fromstring(blip_xml)
                if old is not None:
                    parent = old.getparent()
                    old.addprevious(blip_el)
                    parent.remove(old)
                else:
                    bg._element.append(blip_el)
        if save_inplace(ctx, undo, path, prs.save):
            changed = True
            ctx.ok(path, "背景已%s" % {"delete": "删除", "color": "改为颜色", "image": "改为图片"}[mode])
    undo.finalize(changed=changed)


register(Feature(
    id="change_ppt_background",
    name="删除或修改 PPT 背景",
    category=CATEGORY,
    desc="批量删除或修改 PPT 文件中的背景图片或背景颜色。",
    input_mode=MODE_FILES,
    accepted_exts=PPT_EXTS,
    params=[
        Param("mode", "操作", PARAM_CHOICE, "delete",
              options=[("delete", "删除背景"), ("color", "改为纯色"), ("image", "改为图片")]),
        Param("color", "背景色（#RRGGBB）", PARAM_TEXT, ""),
        Param("image", "背景图片文件", PARAM_FILE, ""),
    ],
    run=_run_change_ppt_background,
))


# ════════ 5. 删除 PPT 中的图片 ════════

def _run_remove_ppt_images(ctx):
    undo = RunUndo(ctx, "删除 PPT 中的图片")
    changed = False
    from pptx.enum.shapes import MSO_SHAPE_TYPE
    for path in _ppt_files(ctx):
        ctx.check_cancel()
        prs = Presentation(path)
        n = 0
        for slide in prs.slides:
            for shape in list(slide.shapes):
                try:
                    if shape.shape_type == MSO_SHAPE_TYPE.PICTURE:
                        shape._element.getparent().remove(shape._element)
                        n += 1
                except Exception:
                    continue
        if save_inplace(ctx, undo, path, prs.save):
            changed = True
            ctx.ok(path, "删除 %d 张图片" % n)
    undo.finalize(changed=changed)


register(Feature(
    id="remove_ppt_images",
    name="删除 PPT 中的图片",
    category=CATEGORY,
    desc="批量删除 PPT 文件中的图片。",
    input_mode=MODE_FILES,
    accepted_exts=PPT_EXTS,
    run=_run_remove_ppt_images,
))


# ════════ 分发 handler：指定页删除/插入（PPT 部分） ════════

def ppt_page_replace(ctx, path, pages_spec, mode, source):
    """删除 PPT 指定页（1-based，逗号分隔）；replace 时先删后用 source 文本新建页。"""
    try:
        pages = [int(x) for x in str(pages_spec).replace("，", ",").split(",") if x.strip()]
    except ValueError:
        return False, "页码格式错误"
    undo = RunUndo(ctx, "替换/删除 PPT 页")
    prs = Presentation(path)
    drop = [p - 1 for p in pages if 1 <= p <= len(prs.slides)]
    if not drop:
        return False, "指定页不存在"
    new_slides = []
    if mode == "replace" and source and os.path.isfile(source):
        with open(source, "r", encoding="utf-8", errors="replace") as f:
            lines = [ln for ln in f.read().splitlines()]
        layout_blank = prs.slide_layouts[6] if len(prs.slide_layouts) > 6 else prs.slide_layouts[0]
        for _ in drop:
            sl = prs.slides.add_slide(layout_blank)
            if lines:
                tf = sl.shapes.title.text_frame if sl.shapes.title else None
                if tf:
                    tf.text = lines[0][:100]
            new_slides.append(sl)
    _drop_slides(prs, drop)
    if new_slides:
        sldIdLst = prs.slides._sldIdLst
        ids = list(sldIdLst)
        for k in range(len(new_slides)):
            nid = ids[-(len(new_slides) - k)]
            sldIdLst.remove(nid)
            sldIdLst.insert(min(drop[0], len(list(sldIdLst)) - 1), nid)
    save_inplace(ctx, undo, path, prs.save)
    undo.finalize(changed=True)
    return True, "处理 %d 页" % len(drop)


def ppt_page_insert(ctx, path, position, source):
    """在 position（1-based，0=开头）插入一页（source 文本作标题）。"""
    pos = int(position or 0)
    if source and os.path.isfile(source):
        with open(source, "r", encoding="utf-8", errors="replace") as f:
            text = f.read().splitlines()[0][:100]
    else:
        text = ""
    undo = RunUndo(ctx, "插入 PPT 页")
    prs = Presentation(path)
    layout_blank = prs.slide_layouts[6] if len(prs.slide_layouts) > 6 else prs.slide_layouts[0]
    sl = prs.slides.add_slide(layout_blank)
    if text:
        tf = sl.shapes.title.text_frame if sl.shapes.title else None
        if tf:
            tf.text = text
        else:
            from pptx.util import Inches
            box = sl.shapes.add_textbox(Inches(1), Inches(1), Inches(6), Inches(1))
            box.text_frame.text = text
    sldIdLst = prs.slides._sldIdLst
    ids = list(sldIdLst)
    nid = ids[-1]
    sldIdLst.remove(nid)
    sldIdLst.insert(min(pos, len(list(sldIdLst))), nid)
    save_inplace(ctx, undo, path, prs.save)
    undo.finalize(changed=True)
    return True, "已插入第 %d 位" % pos
