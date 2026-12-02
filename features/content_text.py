"""B2a 文本族 —— 编码转换 / 空白行 / 重复行 / 行增删改（5 个功能）。

同时对外暴露 text_replace / text_template：
- 供「按规则查找并替换文件内容」跨族分发（content_dispatch）
- 供「指定模板生成文件」的文本模板分支使用
"""

import os

from features.registry import (
    Feature, Param, register,
    MODE_FILES,
    PARAM_TEXT, PARAM_INT, PARAM_BOOL, PARAM_CHOICE,
    collect_files,
)
from features.content_common import (
    RunUndo, save_inplace, read_text,
    TEXT_ENCODINGS, WRITE_ENCODINGS,
)

CATEGORY = "文件内容"

_TEXT_EXTS = [".txt", ".log", ".csv", ".tsv", ".md", ".html", ".htm",
              ".xml", ".ini", ".json", ".yaml", ".yml"]


def _iter_content_files(ctx):
    """ctx.paths（文件/文件夹混合）展开为文件列表。"""
    out = []
    for p in ctx.paths:
        if os.path.isfile(p):
            out.append(p)
        elif os.path.isdir(p):
            out.extend(collect_files([p], recursive=False))
    return out


def _enc_params():
    """文本族读取侧编码参数（auto = chardet 探测，写回保持原编码）。"""
    return [Param("encoding", "编码", PARAM_CHOICE, "auto",
                  options=TEXT_ENCODINGS, help="自动 = chardet 探测后按原编码写回")]


# ════════ 修改文本文件编码 ════════

def _run_change_text_encoding(ctx):
    to_enc = str(ctx.params.get("to_encoding", "utf-8") or "utf-8").strip()
    if to_enc == "auto":
        ctx.fail("(参数)", "目标编码不能为自动")
        return
    undo = RunUndo(ctx, "修改文本文件编码")
    changed = False
    for path in _iter_content_files(ctx):
        ctx.check_cancel()
        try:
            text, src_enc = read_text(path, str(ctx.params.get("encoding", "auto")))
        except Exception as e:
            ctx.fail(path, "读取失败: %s" % e)
            continue
        if save_inplace(ctx, undo, path,
                        lambda out, t=text: open(out, "wb").write(t.encode(to_enc))):
            changed = True
            ctx.ok(path, "%s → %s" % (src_enc, to_enc))
    undo.finalize(changed=changed)


register(Feature(
    id="change_text_encoding",
    name="修改文本文件编码",
    category=CATEGORY,
    desc="批量修改文本文件的编码格式，支持 UTF-8、BIG5、GBK、GB2312 等多种编码。",
    input_mode=MODE_FILES,
    accepted_exts=_TEXT_EXTS,
    params=[
        Param("encoding", "当前编码", PARAM_CHOICE, "auto",
              options=TEXT_ENCODINGS, help="自动 = chardet 探测"),
        Param("to_encoding", "目标编码", PARAM_CHOICE, "utf-8",
              options=WRITE_ENCODINGS),
    ],
    run=_run_change_text_encoding,
))


# ════════ 删除文本文件空白行 ════════

def _run_remove_text_blank(ctx):
    undo = RunUndo(ctx, "删除文本文件空白行")
    changed = False
    for path in _iter_content_files(ctx):
        ctx.check_cancel()
        try:
            text, enc = read_text(path, str(ctx.params.get("encoding", "auto")))
        except Exception as e:
            ctx.fail(path, "读取失败: %s" % e)
            continue
        lines = text.splitlines()
        kept = [l for l in lines if l.strip()]
        if len(kept) == len(lines):
            ctx.skip(path, "没有空白行")
            continue
        sep = "\r\n" if "\r\n" in text else "\n"
        new_text = sep.join(kept)
        if text.endswith(("\n", "\r\n")):
            new_text += sep
        if save_inplace(ctx, undo, path, lambda out, t=new_text: open(out, "w", encoding=enc, newline="").write(t)):
            changed = True
            ctx.ok(path, "删除 %d 行空白" % (len(lines) - len(kept)))
    undo.finalize(changed=changed)


register(Feature(
    id="remove_text_blank_lines",
    name="删除文本文件空白行",
    category=CATEGORY,
    desc="批量删除文本文件中的空白行。",
    input_mode=MODE_FILES,
    accepted_exts=_TEXT_EXTS,
    params=_enc_params(),
    run=_run_remove_text_blank,
))


# ════════ 删除文本文件重复行 ════════

def _run_remove_text_repeat(ctx):
    undo = RunUndo(ctx, "删除文本文件重复行")
    changed = False
    for path in _iter_content_files(ctx):
        ctx.check_cancel()
        try:
            text, enc = read_text(path, str(ctx.params.get("encoding", "auto")))
        except Exception as e:
            ctx.fail(path, "读取失败: %s" % e)
            continue
        lines = text.splitlines()
        seen = set()
        kept = []
        for l in lines:
            key = l.rstrip()
            if key in seen:
                continue
            seen.add(key)
            kept.append(l)
        dup = len(lines) - len(kept)
        if dup == 0:
            ctx.skip(path, "没有重复行")
            continue
        sep = "\r\n" if "\r\n" in text else "\n"
        new_text = sep.join(kept)
        if text.endswith(("\n", "\r\n")):
            new_text += sep
        if save_inplace(ctx, undo, path, lambda out, t=new_text: open(out, "w", encoding=enc, newline="").write(t)):
            changed = True
            ctx.ok(path, "删除 %d 行重复" % dup)
    undo.finalize(changed=changed)


register(Feature(
    id="remove_text_repeat_lines",
    name="删除文本文件重复行",
    category=CATEGORY,
    desc="批量删除 txt、html、xml 等文本文件中的多余的重复行（保留首次出现）。",
    input_mode=MODE_FILES,
    accepted_exts=_TEXT_EXTS,
    params=_enc_params(),
    run=_run_remove_text_repeat,
))


# ════════ 删除或替换文本文件的行 ════════

def _run_replace_text_line(ctx):
    spec = str(ctx.params.get("lines_spec", "")).strip()
    mode = ctx.params.get("mode", "delete")
    replace_text = str(ctx.params.get("replace_text", ""))
    if not spec:
        ctx.fail("(参数)", "请填写行号（如 1,3,5-8 或 all）")
        return
    undo = RunUndo(ctx, "删除或替换文本文件的行")
    changed = False
    for path in _iter_content_files(ctx):
        ctx.check_cancel()
        try:
            text, enc = read_text(path, str(ctx.params.get("encoding", "auto")))
        except Exception as e:
            ctx.fail(path, "读取失败: %s" % e)
            continue
        lines = text.splitlines()
        # 解析目标行号
        targets = set()
        spec_ok = True
        for part in spec.split(","):
            part = part.strip()
            if not part:
                continue
            if part.lower() == "all":
                targets.update(range(1, len(lines) + 1))
                break
            if "-" in part and not part.lstrip("-").isdigit():
                a, _, b = part.partition("-")
                try:
                    a, b = int(a), int(b)
                except ValueError:
                    spec_ok = False
                    break
                if a < 1 or b < a or b > len(lines):
                    ctx.fail(path, "行号 %s 超出范围（共 %d 行）" % (part, len(lines)))
                    spec_ok = False
                    break
                targets.update(range(a, b + 1))
            else:
                try:
                    p = int(part)
                except ValueError:
                    ctx.fail(path, "行号格式无效: %s" % part)
                    spec_ok = False
                    break
                if p < 1 or p > len(lines):
                    ctx.fail(path, "行号 %d 超出范围（共 %d 行）" % (p, len(lines)))
                    spec_ok = False
                    break
                targets.add(p)
        if not spec_ok:
            continue
        sep = "\r\n" if "\r\n" in text else "\n"
        kept = []
        n = 0
        for i, l in enumerate(lines, 1):
            if i in targets:
                n += 1
                if mode == "replace" and replace_text:
                    kept.append(replace_text)
            else:
                kept.append(l)
        if n == 0:
            ctx.skip(path, "无匹配行")
            continue
        new_text = sep.join(kept)
        if text.endswith(("\n", "\r\n")):
            new_text += sep
        verb = "替换" if mode == "replace" and replace_text else "删除"
        if save_inplace(ctx, undo, path, lambda out, t=new_text: open(out, "w", encoding=enc, newline="").write(t)):
            changed = True
            ctx.ok(path, "%s %d 行" % (verb, len(targets)))
    undo.finalize(changed=changed)


register(Feature(
    id="replace_text_line",
    name="删除或替换文本文件的行",
    category=CATEGORY,
    desc="批量删除文本文件中的指定行或将指定行替换为新内容。",
    input_mode=MODE_FILES,
    accepted_exts=_TEXT_EXTS,
    params=[
        Param("lines_spec", "行号", PARAM_TEXT, "1,3,5-8",
              help="行号列表（1 起），如 1,3,5-8 或 all"),
        Param("mode", "操作", PARAM_CHOICE, "delete",
              options=[("delete", "删除"), ("replace", "替换")]),
        Param("replace_text", "替换为", PARAM_TEXT, "",
              help="操作=替换 时填写；留空则该行为删除"),
    ] + _enc_params(),
    run=_run_replace_text_line,
))


# ════════ 在文本文件的指定位置插入行 ════════

def _run_insert_text_line(ctx):
    line = str(ctx.params.get("line", ""))
    pos = ctx.params.get("position", 0)
    try:
        pos = int(pos)
    except (TypeError, ValueError):
        ctx.fail("(参数)", "位置须为整数")
        return
    undo = RunUndo(ctx, "在文本文件的指定位置插入行")
    changed = False
    for path in _iter_content_files(ctx):
        ctx.check_cancel()
        try:
            text, enc = read_text(path, str(ctx.params.get("encoding", "auto")))
        except Exception as e:
            ctx.fail(path, "读取失败: %s" % e)
            continue
        lines = text.splitlines()
        sep = "\r\n" if "\r\n" in text else "\n"
        if pos >= 1 and pos <= len(lines):
            idx = pos - 1
        else:
            idx = len(lines)  # 0 / 负数 / 越界 → 末尾
        lines.insert(idx, line)
        new_text = sep.join(lines)
        if text.endswith(("\n", "\r\n")):
            new_text += sep
        if save_inplace(ctx, undo, path, lambda out, t=new_text: open(out, "w", encoding=enc, newline="").write(t)):
            changed = True
            ctx.ok(path, "插入到第 %s 行" % (pos if 1 <= pos <= len(lines) else "末尾"))
    undo.finalize(changed=changed)


register(Feature(
    id="insert_text_line",
    name="在文本文件的指定位置插入行",
    category=CATEGORY,
    desc="批量在文本文件中的指定位置插入行。",
    input_mode=MODE_FILES,
    accepted_exts=_TEXT_EXTS,
    params=[
        Param("position", "位置（第 N 行之前，0=末尾）", PARAM_INT, 0),
        Param("line", "插入内容", PARAM_TEXT, ""),
    ] + _enc_params(),
    run=_run_insert_text_line,
))


# ════════ 文本替换 handler（供跨族分发 #1/#2 调用） ════════

def text_replace(ctx, path, rule, params, undo=None):
    """对单个文本文件执行查找替换。返回 (ok, detail)。

    rule: core.rules.ReplaceRule；params 可含 encoding（默认 auto）。
    原编码写回（auto 探测到的编码），避免改变既有编码。
    undo 可传入跨文件共享的 RunUndo（分发场景）；自建时自行 finalize。
    """
    own = undo is None
    undo = undo or RunUndo(ctx, "按规则查找并替换文件内容")
    try:
        text, enc = read_text(path, str(params.get("encoding", "auto")))
    except Exception as e:
        return False, "读取失败: %s" % e
    new_text = rule.apply(text)
    if new_text == text:
        return False, "未找到匹配"
    if not save_inplace(ctx, undo, path,
                        lambda out, t=new_text, e=enc: open(out, "w", encoding=e, newline="").write(t)):
        return False, "写入失败"
    if own:
        undo.finalize(changed=True)
    return True, "已替换"


def text_template(template_path, data_rows, out_dir, out_name):
    """文本模板：把 data_rows[i]（表头+值）填充进模板 {{列名}} 占位符，写新文件。

    返回 (out_path, None) 或 (None, err)。
    """
    with open(template_path, "r", encoding="utf-8") as f:
        content = f.read()
    headers, values = data_rows
    text = content
    for h, v in zip(headers, values):
        text = text.replace("{{%s}}" % h, "" if v is None else str(v))
    out = os.path.join(out_dir, out_name)
    with open(out, "w", encoding="utf-8", newline="") as f:
        f.write(text)
    return out, None
