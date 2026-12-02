"""B2b Word 族 —— 页眉页脚 / 图片 / 批注 / 链接 / 域 / 格式 / 修订 / 空白（9 个功能）。

同时对外暴露供「跨族分发」使用的 handler：
- word_replace / word_template：文本查找替换、模板生成（content_dispatch 调用）
- word_page_replace / word_page_insert：指定页删除/替换/插入（content_dispatch 调用）
  Word 的「页」以节（section）为准 —— 1 节 ≈ 1 页（PPT 为幻灯片、PDF 为物理页）。
"""

import io
import os
import re
import zipfile

from lxml import etree

from docx import Document
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.oxml.ns import qn

from features.registry import (
    Feature, Param, register,
    MODE_FILES,
    PARAM_TEXT, PARAM_INT, PARAM_BOOL, PARAM_CHOICE, PARAM_FILE,
)
from features.content_common import RunUndo, save_inplace

CATEGORY = "文件内容"

WORD_EXTS = [".docx", ".docm"]


# ── 内部工具 ──

def _all_hf_parts(doc, only_defined=True):
    """全部「真实存在」的页眉/页脚 part（默认/奇偶/首页各节）。"""
    parts = []
    for s in doc.sections:
        for getter in (lambda s=s: s.header, lambda s=s: s.footer,
                       lambda s=s: getattr(s, "even_page_header", None) and s.even_page_header,
                       lambda s=s: getattr(s, "even_page_footer", None) and s.even_page_footer,
                       lambda s=s: getattr(s, "first_page_header", None) and s.first_page_header,
                       lambda s=s: getattr(s, "first_page_footer", None) and s.first_page_footer):
            hf = getter()
            if hf is None:
                continue
            if only_defined and hf.is_linked_to_previous:
                continue
            parts.append(hf)
    return parts


def _settings_el(doc):
    """settings.xml 的 lxml 元素（兼容新旧 python-docx 取法）。"""
    try:
        s = doc.settings
        for attr in ("element", "_element"):
            el = getattr(s, attr, None)
            if el is not None:
                return el
    except Exception:
        pass
    for _rid, rel in doc.part.rels.items():
        if rel.reltype == RT.SETTINGS:
            return rel.target_part._element
    raise RuntimeError("找不到 settings part")


def _body_paras(doc):
    return doc.paragraphs


def _table_paras(doc):
    out = []
    for t in doc.tables:
        for row in t.rows:
            for cell in row.cells:
                out.extend(cell.paragraphs)
    return out


def _drop_rels_by_reltype(doc, pred):
    """删除 doc part 中满足 pred(reltype) 的关系；返回删除条数。"""
    n = 0
    for rid, rel in list(doc.part.rels.items()):
        if pred(rel.reltype):
            doc.part.drop_rel(rid)
            n += 1
    return n


# ════════ 1. 添加 Word 页眉页脚 ════════

def _hf_text(hf, left, center, right):
    """页眉/页脚三栏（制表位分隔）；全空则清空。"""
    paras = hf.paragraphs
    p0 = paras[0]
    for p in paras[1:]:
        p._p.getparent().remove(p._p)
    for r in list(p0._p):
        p0._p.remove(r)
    text = "\t".join(t for t in (left, center, right) if t)
    if text:
        p0.add_run(text)


def _run_add_word_header_footer(ctx):
    L = lambda k: str(ctx.params.get(k, "") or "")
    undo = RunUndo(ctx, "添加 Word 页眉页脚")
    changed = False
    for path in _word_files(ctx):
        ctx.check_cancel()
        doc = Document(path)
        for s in doc.sections:
            for hf, vals in (
                (s.header, (L("header_left"), L("header_center"), L("header_right"))),
                (s.footer, (L("footer_left"), L("footer_center"), L("footer_right"))),
            ):
                if not any(vals):
                    continue
                hf.is_linked_to_previous = False
                _hf_text(hf, *vals)
        if save_inplace(ctx, undo, path, doc.save):
            changed = True
            ctx.ok(path, "页眉页脚已写入")
    undo.finalize(changed=changed)


def _word_files(ctx):
    out = []
    for p in ctx.paths:
        if os.path.isfile(p):
            out.append(p)
        else:
            from features.registry import collect_files
            out.extend(collect_files([p], recursive=False))
    return out


register(Feature(
    id="add_word_header_footer",
    name="添加 Word 页眉页脚",
    category=CATEGORY,
    desc="批量给 Word 文件添加页眉与页脚，支持嵌入页码。",
    input_mode=MODE_FILES,
    accepted_exts=WORD_EXTS,
    params=[
        Param("header_left", "页眉-左", PARAM_TEXT, ""),
        Param("header_center", "页眉-中", PARAM_TEXT, ""),
        Param("header_right", "页眉-右", PARAM_TEXT, ""),
        Param("footer_left", "页脚-左", PARAM_TEXT, ""),
        Param("footer_center", "页脚-中", PARAM_TEXT, ""),
        Param("footer_right", "页脚-右", PARAM_TEXT, "",
              help="页码嵌入：页脚任意栏填 &P = 当前页，&N = 总页数，如 &P / &N"),
    ],
    run=_run_add_word_header_footer,
))


# ════════ 2. 删除 Word 页眉页脚 ════════

def _run_remove_word_header_footer(ctx):
    undo = RunUndo(ctx, "删除 Word 页眉页脚")
    changed = False
    for path in _word_files(ctx):
        ctx.check_cancel()
        doc = Document(path)
        touched = 0
        for hf in _all_hf_parts(doc):
            before = len(hf.paragraphs) + len(hf.tables)
            for p in list(hf.paragraphs):
                p._p.getparent().remove(p._p)
            for t in list(hf.tables):
                t._tbl.getparent().remove(t._tbl)
            hf.add_paragraph()
            if before > 1:
                touched += 1
        if save_inplace(ctx, undo, path, doc.save):
            changed = True
            ctx.ok(path, "已清空 %d 个页眉页脚" % touched)
    undo.finalize(changed=changed)



register(Feature(
    id="remove_word_header_footer",
    name="删除 Word 页眉页脚",
    category=CATEGORY,
    desc="批量删除 Word 文件中的页眉和页脚。",
    input_mode=MODE_FILES,
    accepted_exts=WORD_EXTS,
    run=_run_remove_word_header_footer,
))


# ════════ 3. 删除 Word 中的图片 ════════

def _remove_images_in_el(el):
    """删除元素树中所有图片/嵌入对象。返回删除数量。"""
    n = 0
    for tag in ("w:drawing", "w:pict", "w:object"):
        for e in list(el.iter(qn(tag))):
            run = e.getparent()
            while run is not None and run.tag != qn("w:r"):
                run = run.getparent()
            target = run if run is not None else e
            target.getparent().remove(target)
            n += 1
    return n


def _run_remove_word_images(ctx):
    inc_hf = bool(ctx.params.get("include_hf", True))
    undo = RunUndo(ctx, "删除 Word 中的图片")
    changed = False
    for path in _word_files(ctx):
        ctx.check_cancel()
        doc = Document(path)
        n = _remove_images_in_el(doc.element.body)
        if inc_hf:
            for hf in _all_hf_parts(doc):
                n += _remove_images_in_el(hf._element)
        # 清理不再被引用的图片关系
        refs = set()
        for part in [doc.part] + [hf.part for hf in _all_hf_parts(doc, only_defined=False)]:
            try:
                refs.update(re.findall(rb'r:(?:embed|id|link)="([^"]+)"', part.blob))
            except Exception:
                pass
        for rid, rel in list(doc.part.rels.items()):
            if rel.reltype == RT.IMAGE and rid.encode() not in refs:
                try:
                    doc.part.drop_rel(rid)
                except Exception:
                    pass
        if save_inplace(ctx, undo, path, doc.save):
            changed = True
            ctx.ok(path, "删除 %d 张图片" % n)
    undo.finalize(changed=changed)


register(Feature(
    id="remove_word_images",
    name="删除 Word 中的图片",
    category=CATEGORY,
    desc="批量删除 Word 文件中的图片，可以选择删除页眉页脚中的图片，也可以删除正文中的图片。",
    input_mode=MODE_FILES,
    accepted_exts=WORD_EXTS,
    params=[Param("include_hf", "同时删除页眉页脚中的图片", PARAM_BOOL, True)],
    run=_run_remove_word_images,
))


# ════════ 4. 删除 Word 中的批注 ════════

def _run_remove_word_comments(ctx):
    undo = RunUndo(ctx, "删除 Word 中的批注")
    changed = False
    for path in _word_files(ctx):
        ctx.check_cancel()
        doc = Document(path)
        n = 0
        for tag in ("w:commentRangeStart", "w:commentRangeEnd"):
            for e in list(doc.element.body.iter(qn(tag))):
                e.getparent().remove(e)
                n += 1
        for r in list(doc.element.body.iter(qn("w:r"))):
            if r.find(qn("w:commentReference")) is not None:
                r.getparent().remove(r)
                n += 1
        _drop_rels_by_reltype(doc, lambda rt: "comment" in rt.lower())
        if save_inplace(ctx, undo, path, doc.save):
            changed = True
            ctx.ok(path, "删除批注 %d 处" % n)
    undo.finalize(changed=changed)


register(Feature(
    id="remove_word_comments",
    name="删除 Word 中的批注",
    category=CATEGORY,
    desc="批量删除 Word 文件中的批注信息。",
    input_mode=MODE_FILES,
    accepted_exts=WORD_EXTS,
    run=_run_remove_word_comments,
))


# ════════ 5. 取消 Word 中的链接 ════════

def _unwrap_hyperlinks(el):
    """w:hyperlink → 其内部 run 原样保留为普通文本。"""
    n = 0
    for hl in list(el.iter(qn("w:hyperlink"))):
        parent = hl.getparent()
        i = parent.index(hl)
        for child in list(hl):
            hl.remove(child)
            parent.insert(i, child)
            i += 1
        parent.remove(hl)
        n += 1
    return n


def _run_remove_word_links(ctx):
    undo = RunUndo(ctx, "取消 Word 中的链接")
    changed = False
    for path in _word_files(ctx):
        ctx.check_cancel()
        doc = Document(path)
        n = _unwrap_hyperlinks(doc.element.body)
        for hf in _all_hf_parts(doc):
            n += _unwrap_hyperlinks(hf._element)
        _drop_rels_by_reltype(doc, lambda rt: rt == RT.HYPERLINK)
        if save_inplace(ctx, undo, path, doc.save):
            changed = True
            ctx.ok(path, "取消链接 %d 个" % n)
    undo.finalize(changed=changed)


register(Feature(
    id="remove_word_links",
    name="取消 Word 中的链接",
    category=CATEGORY,
    desc="批量取消 Word 文件中的网址链接，防止单击跳转。",
    input_mode=MODE_FILES,
    accepted_exts=WORD_EXTS,
    run=_run_remove_word_links,
))


# ════════ 6. 更新或删除 Word 中的域 ════════

def _remove_field_elements(el):
    """删除 fldChar/instrText 型域与 fldSimple 域。"""
    n = 0
    for r in list(el.iter(qn("w:r"))):
        if r.find(qn("w:fldChar")) is not None or r.find(qn("w:instrText")) is not None:
            r.getparent().remove(r)
            n += 1
    for fs in list(el.iter(qn("w:fldSimple"))):
        fs.getparent().remove(fs)
        n += 1
    return n


def _run_update_or_remove_word_fields(ctx):
    mode = ctx.params.get("mode", "update")
    undo = RunUndo(ctx, "更新或删除 Word 中的域")
    changed = False
    for path in _word_files(ctx):
        ctx.check_cancel()
        doc = Document(path)
        if mode == "delete":
            n = _remove_field_elements(doc.element.body)
            for hf in _all_hf_parts(doc):
                n += _remove_field_elements(hf._element)
            detail = "删除 %d 处域" % n
        else:
            # 让 Word 打开时自动重算域（PAGE / DATE / REF 等）
            s = _settings_el(doc)
            if s.find(qn("w:updateFields")) is None:
                s.append(_new_el("w:updateFields", {"w:val": "true"}))
            detail = "已标记打开时更新域"
        if save_inplace(ctx, undo, path, doc.save):
            changed = True
            ctx.ok(path, detail)
    undo.finalize(changed=changed)


from docx.shared import Pt  # noqa: E402


def _new_el(tag, attrs=None):
    el = etree.SubElement(etree.Element("root"), qn(tag))
    for k, v in (attrs or {}).items():
        el.set(qn(k), v)
    return el


register(Feature(
    id="update_or_remove_word_fields",
    name="更新或删除 Word 中的域",
    category=CATEGORY,
    desc="批量更新或删除 Word 文件中的域。",
    input_mode=MODE_FILES,
    accepted_exts=WORD_EXTS,
    params=[Param("mode", "操作", PARAM_CHOICE, "update",
                   options=[("update", "更新域(打开时重算)"), ("delete", "删除域")])],
    run=_run_update_or_remove_word_fields,
))


# ════════ 7. 设置 Word 格式 ════════

from docx.enum.text import WD_ALIGN_PARAGRAPH  # noqa: E402
from docx.text.paragraph import Paragraph  # noqa: E402
from docx.shared import Pt  # noqa: E402



def _fval(v):
    try:
        v = float(v)
    except (TypeError, ValueError):
        return None
    return v


def _run_set_word_format(ctx):
    sb, sa, ls = _fval(ctx.params.get("space_before")), _fval(ctx.params.get("space_after")), \
        _fval(ctx.params.get("line_spacing"))
    align = ctx.params.get("alignment", "none")
    undo = RunUndo(ctx, "设置 Word 格式")
    changed = False
    for path in _word_files(ctx):
        ctx.check_cancel()
        doc = Document(path)
        n = 0
        for p_el in doc.element.body.iter(qn("w:p")):
            p = Paragraph(p_el, doc)
            f = p.paragraph_format
            if sb is not None and sb >= 0:
                f.space_before = Pt(sb)
            if sa is not None and sa >= 0:
                f.space_after = Pt(sa)
            if ls is not None and ls > 0:
                f.line_spacing = ls
            if align != "none":
                f.alignment = {"left": WD_ALIGN_PARAGRAPH.LEFT,
                               "center": WD_ALIGN_PARAGRAPH.CENTER,
                               "right": WD_ALIGN_PARAGRAPH.RIGHT,
                               "justify": WD_ALIGN_PARAGRAPH.JUSTIFY}[align]
            n += 1
        if save_inplace(ctx, undo, path, doc.save):
            changed = True
            ctx.ok(path, "已设置 %d 个段落" % n)
    undo.finalize(changed=changed)


register(Feature(
    id="set_word_format",
    name="设置 Word 格式",
    category=CATEGORY,
    desc="批量设置 Word 文件的段前段后间距等格式信息。",
    input_mode=MODE_FILES,
    accepted_exts=WORD_EXTS,
    params=[
        Param("space_before", "段前距(pt，留空不改变)", PARAM_TEXT, ""),
        Param("space_after", "段后距(pt，留空不改变)", PARAM_TEXT, ""),
        Param("line_spacing", "行距倍数(留空不改变)", PARAM_TEXT, ""),
        Param("alignment", "对齐", PARAM_CHOICE, "none",
              options=[("none", "不改变"), ("left", "左对齐"), ("center", "居中"),
                       ("right", "右对齐"), ("justify", "两端对齐")]),
    ],
    run=_run_set_word_format,
))


# ════════ 8. 接受或拒绝 Word 修订 ════════

def _unwrap(el):
    parent = el.getparent()
    i = parent.index(el)
    for child in list(el):
        el.remove(child)
        parent.insert(i, child)
        i += 1
    parent.remove(el)


def _run_word_revisions(ctx):
    accept = ctx.params.get("action", "accept") == "accept"
    undo = RunUndo(ctx, "接受或拒绝 Word 修订")
    changed = False
    for path in _word_files(ctx):
        ctx.check_cancel()
        doc = Document(path)
        body = doc.element.body
        n = 0
        if accept:
            for e in list(body.iter(qn("w:del"))):
                e.getparent().remove(e)
                n += 1
            for e in list(body.iter(qn("w:ins"))):
                _unwrap(e)
                n += 1
            for e in list(body.iter(qn("w:moveFrom"))):
                e.getparent().remove(e)
            for e in list(body.iter(qn("w:moveTo"))):
                _unwrap(e)
        else:
            for e in list(body.iter(qn("w:ins"))):
                e.getparent().remove(e)
                n += 1
            for e in list(body.iter(qn("w:del"))):
                _unwrap(e)
                n += 1
            # 拒绝修订 = 恢复被删文本：w:delText → w:t
            for dt in list(body.iter(qn("w:delText"))):
                dt.tag = qn("w:t")
            for e in list(body.iter(qn("w:moveFrom"))):
                _unwrap(e)
            for e in list(body.iter(qn("w:moveTo"))):
                e.getparent().remove(e)
        if save_inplace(ctx, undo, path, doc.save):
            changed = True
            ctx.ok(path, "已%s修订 %d 处" % ("接受" if accept else "拒绝", n))
    undo.finalize(changed=changed)


register(Feature(
    id="word_revisions",
    name="接受或拒绝 Word 修订",
    category=CATEGORY,
    desc="批量接受或拒绝 Word 文件中的所有修订。",
    input_mode=MODE_FILES,
    accepted_exts=WORD_EXTS,
    params=[Param("action", "操作", PARAM_CHOICE, "accept",
                   options=[("accept", "接受全部修订"), ("reject", "拒绝全部修订")])],
    run=_run_word_revisions,
))


# ════════ 9. 删除 Word 空白内容 ════════

def _run_remove_word_empty(ctx):
    undo = RunUndo(ctx, "删除 Word 空白内容")
    changed = False
    for path in _word_files(ctx):
        ctx.check_cancel()
        doc = Document(path)
        body = doc.element.body
        n = 0
        for p in list(body.findall(qn("w:p"))):
            has_content = False
            for child in p.iter():
                if child.tag in (qn("w:t"), qn("w:drawing"), qn("w:pict"),
                                 qn("w:br"), qn("w:tbl"), qn("w:object")):
                    txt = child.text if child.tag == qn("w:t") else None
                    if child.tag == qn("w:t"):
                        if txt and txt.strip():
                            has_content = True
                            break
                    else:
                        has_content = True
                        break
            if has_content:
                continue
            body.remove(p)
            n += 1
        if save_inplace(ctx, undo, path, doc.save):
            changed = True
            ctx.ok(path, "删除 %d 个空段落" % n)
    undo.finalize(changed=changed)


register(Feature(
    id="remove_word_empty",
    name="删除 Word 空白内容",
    category=CATEGORY,
    desc="批量删除 Word 文档中的空白页和空白行。",
    input_mode=MODE_FILES,
    accepted_exts=WORD_EXTS,
    run=_run_remove_word_empty,
))


# ════════ 分发 handler ════════

def _replace_paragraphs(doc, rule_or_pairs):
    """段落级查找替换：段落内 run 文本合并后替换（段内格式统一为首 run）。

    rule_or_pairs: ReplaceRule（单规则）或 [(old, new), ...]（模板列对）。
    返回替换段落数。
    """
    def make_replacer(rule):
        return lambda t: rule.apply(t)

    repl_funcs = []
    if hasattr(rule_or_pairs, "apply"):
        repl_funcs = [make_replacer(rule_or_pairs)]
    else:
        repl_funcs = [lambda t, o=o, n=n: t.replace(o, n) for o, n in rule_or_pairs]

    count = 0
    paras = _body_paras(doc) + _table_paras(doc)
    for p in paras:
        full = p.text
        new = full
        for rf in repl_funcs:
            new = rf(new)
        if new == full:
            continue
        runs = p.runs
        if not runs:
            continue
        runs[0].text = new
        for r in runs[1:]:
            r.text = ""
        count += 1
    return count


def word_replace(ctx, path, rule, params, undo=None):
    """Word 查找替换 handler（供跨族分发 #1/#2）。返回 (ok, detail)。"""
    own = undo is None
    undo = undo or RunUndo(ctx, "按规则查找并替换文件内容")
    doc = Document(path)
    n = _replace_paragraphs(doc, rule)
    if n == 0:
        return False, "未找到匹配"
    if not save_inplace(ctx, undo, path, doc.save):
        return False, "写入失败"
    if own:
        undo.finalize(changed=True)
    return True, "替换 %d 段" % n


def word_template(template_path, data_pairs, out_path):
    """Word 模板：data_pairs [(列名, 值)] 填充 {{列名}} 占位符，写新文件。"""
    doc = Document(template_path)
    pairs = [("{{%s}}" % c, v) for c, v in data_pairs]
    _replace_paragraphs(doc, pairs)
    doc.save(out_path)
    return out_path, None


def word_page_replace(ctx, path, pages_spec, mode, source, undo):
    """Word 指定「页」（=节）删除或替换。source: 图片或文本文件（替换时）。"""
    doc = Document(path)
    total = len(doc.sections)
    pages, err = _parse_spec(pages_spec, total, allow_all=True)
    if err:
        return False, err
    body = doc.element.body
    children = list(body)
    body_sect = [e for e in children if e.tag == qn("w:sectPr")]
    assert body_sect, "无 body 级 sectPr"  # 正常 docx 必有
    # 各节结束元素（节 i 内容 = children[start_i..end_i]；节内 sectPr 所在子元素即 end）
    inner = [e for e in children
             if e.tag != qn("w:sectPr") and e.find(".//" + qn("w:sectPr")) is not None]
    ends = inner + [body_sect[0]]            # total 个结束元素
    starts = [children[0]] + ends[:-1]        # start_i(>0) = ends[i-1]（按元素引用）

    idx = {id(e): k for k, e in enumerate(children)}
    new_els = _content_elements(doc, source) if mode == "replace" else []
    for s in sorted(pages, reverse=True):
        i = s - 1
        if i >= total:
            continue
        i0 = 0 if i == 0 else idx[id(starts[i])] + 1
        i1 = idx[id(ends[i])]
        if i == total - 1:
            i1 -= 1   # 最后一节内容止于 body 级 sectPr 之前（sectPr 本身要保留）
        for el in children[i0:i1 + 1]:
            body.remove(el)
        if mode == "replace" and new_els:
            anchor = ends[i - 1] if i > 0 else None
            for el in new_els:
                if anchor is not None:
                    anchor.addnext(el)
                else:
                    body.insert(0, el)
    if save_inplace(ctx, undo, path, doc.save):
        return True, "已%s %d 页" % ("替换" if mode == "replace" else "删除", len(pages))
    return False, "写入失败"


def word_page_insert(ctx, path, position, source, undo):
    """在 Word 第 N「页」（=节）之前插入页内容；0/越界 = 末尾。"""
    doc = Document(path)
    total = len(doc.sections)
    pos = int(position or 0)
    body = doc.element.body
    children = list(body)
    body_sect = [e for e in children if e.tag == qn("w:sectPr")]
    inner = [e for e in children
             if e.tag != qn("w:sectPr") and e.find(".//" + qn("w:sectPr")) is not None]
    ends = inner + [body_sect[0]]
    # 插入锚点（after 语义）：第 N 页之前 = 第 N-1 节结束元素之后；N=1 为正文开头；越界为末尾
    n = min(max(pos, 1), total + 1)          # 1..total+1
    new_els = _content_elements(doc, source)
    if n == 1:
        for el in new_els:
            body.insert(0, el)
    elif n <= total:
        anchor = ends[n - 2]
        for el in new_els:
            anchor.addnext(el)
    else:  # 末尾：body 级 sectPr 之前
        for el in new_els:
            body_sect[0].addprevious(el)
    if save_inplace(ctx, undo, path, doc.save):
        return True, "已插入"
    return False, "写入失败"


def _content_elements(doc, source):
    """把源文件（图片/文本）转成 body 级 w:p 元素列表。"""
    ext = os.path.splitext(source or "")[1].lower()
    els = []
    if ext in (".png", ".jpg", ".jpeg", ".bmp", ".gif"):
        # 追加临时段落 → 取元素
        p = doc.add_paragraph()
        run = p.add_run()
        run.add_picture(source, width=None)
        els.append(p._p)
        p._p.getparent().remove(p._p)
    else:
        with open(source, "r", encoding="utf-8") as f:
            for line in f.read().splitlines():
                p = doc.add_paragraph(line)
                els.append(p._p)
                p._p.getparent().remove(p._p)
    return els


def _parse_spec(spec, total, allow_all=False):
    from features.content_common import parse_page_spec
    return parse_page_spec(spec, total, allow_all)


# ════════ 指定模板生成文件（Excel 数据源，类似邮件合并） ════════

def _read_merge_rows(excel_path):
    from openpyxl import load_workbook
    wb = load_workbook(excel_path, data_only=True)
    ws = wb.active
    rows = list(ws.iter_rows(values_only=True))
    if len(rows) < 2:
        return [], []
    cols = [str(c) if c is not None else ("col%d" % i) for i, c in enumerate(rows[0])]
    data = []
    for row in rows[1:]:
        if all(c is None for c in row):
            continue
        data.append({c: ("" if v is None else str(v)) for c, v in zip(cols, row)})
    return cols, data


def _fill_template_text(text, row):
    out = text
    for k, v in row.items():
        out = out.replace("{{%s}}" % k, v)
    return out


def _run_create_file_from_template(ctx):
    from docx import Document
    template = str(ctx.params.get("template", "") or "")
    excel = str(ctx.params.get("excel", "") or "")
    outdir = str(ctx.params.get("outdir", "") or "")
    if not template or not os.path.isfile(template):
        for path in ctx.paths:
            ctx.fail(path, "需要模板文件")
        return
    if not excel or not os.path.isfile(excel):
        for path in ctx.paths:
            ctx.fail(path, "需要数据源 Excel")
        return
    cols, rows = _read_merge_rows(excel)
    if not rows:
        for path in ctx.paths:
            ctx.fail(path, "数据源没有数据行")
        return
    undo = RunUndo(ctx, "模板生成文件（%d 个）" % len(rows))
    stem = os.path.splitext(os.path.basename(template))[0]
    outdir = outdir or os.path.dirname(template) or "."
    os.makedirs(outdir, exist_ok=True)
    ext = os.path.splitext(template)[1].lower()
    created = []
    for i, row in enumerate(rows, 1):
        out_path = os.path.join(outdir, "%s_%d%s" % (stem, i, ext))
        if ext == ".docx":
            word_template(template, list(row.items()), out_path)
        else:
            with open(template, "r", encoding="utf-8") as f:
                text = _fill_template_text(f.read(), row)
            with open(out_path, "w", encoding="utf-8", newline="") as f:
                f.write(text)
        created.append(out_path)
        undo.created(out_path)
    undo.finalize(changed=bool(created))
    ctx.ok(template, "生成 %d 个文件 → %s" % (len(created), outdir))


register(Feature(
    id="create_file_from_template",
    name="指定模板生成文件",
    category=CATEGORY,
    desc="指定一个模板文件和一个 Excel 数据源，将 Excel 中每一行数据填充到模板（{{列名}} 占位符），为每行创建一个新文件，类似 Office 邮件合并。",
    input_mode=MODE_FILES,
    accepted_exts=[".docx", ".txt"],
    params=[
        Param("template", "模板文件（Word/文本）", PARAM_FILE, ""),
        Param("excel", "数据源 Excel（首行=列名）", PARAM_FILE, ""),
        Param("outdir", "输出目录（默认模板所在目录）", PARAM_TEXT, ""),
    ],
    run=_run_create_file_from_template,
))
