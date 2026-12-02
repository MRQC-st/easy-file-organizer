"""B7a「其它」族 —— 15 个功能（对标 wodeabc /OTHER_TAB）。

文件归集：按扩展名分类、文件/文件夹归集复制、复制到多个位置、
  给文件创建同名文件夹。
Excel 导入：复制文件或文件夹（源→目标两列）、批量创建路径（单列）；
  表头自动识别（首行含 路径/源/目标/path 等关键词时跳过）。
删除：文件/文件夹，默认 send2trash 进回收站（安全默认），可选彻底删除；
  支持仅预览不执行。
工具：正则测试（全匹配+分组+命名组+替换预览）、正则积木生成器
  （结构化参数拼装，非图形界面，如实标注）、我的 IP、剪贴板处理
  （单次处理回写；常驻监听由 UI 层循环调用，非工具能承担）、
  JSON 编辑器（校验/格式化/压缩/键排序，报错带行列号）、文本差异对比。

诚实边界：正则生成器是工具级积木拼装；剪贴板监听只做单次处理；
外网 IP 走公共 API（ipify/ip.sb 多重回退），离线时返回内网 IP 并标注失败。
"""

import difflib
import json
import os
import re
import shutil
import socket
import urllib.request

from features.content_common import RunUndo
from core.export import read_table
from core.undo import UndoOp
from features.registry import (
    Feature, Param, register,
    MODE_FILES, MODE_FOLDERS, MODE_BOTH, MODE_PARAMS,
    PARAM_TEXT, PARAM_TEXTAREA, PARAM_INT, PARAM_BOOL, PARAM_CHOICE,
    PARAM_FILE, PARAM_FOLDER,
    collect_files,
)

CATEGORY = "其它"

# ════════ 通用辅助 ════════

CASE_NONE, CASE_UPPER, CASE_LOWER, CASE_TITLE = ("none", "upper", "lower", "title")


def _bool_param(ctx, key, default=False):
    v = ctx.params.get(key, default)
    if isinstance(v, str):
        return v.strip().lower() in ("true", "1", "yes", "是")
    return bool(v)


def _int_param(ctx, key, default=0):
    raw = ctx.params.get(key, default)
    try:
        return int(str(raw).strip())
    except (TypeError, ValueError):
        return default


def _unique_dir(parent, name):
    """parent 下找不冲突的子目录名。"""
    cand = os.path.join(parent, name)
    n = 1
    while os.path.exists(cand):
        cand = os.path.join(parent, "%s(%d)" % (name, n))
        n += 1
    return cand


def _unique_dest(dest):
    """目标路径已存在时加 (1) (2) 后缀（文件在扩展名前，目录在名尾）。"""
    if not os.path.exists(dest):
        return dest
    if os.path.isdir(dest):
        parent, name = os.path.split(dest)
        return _unique_dir(parent, name)
    stem, ext = os.path.splitext(dest)
    n = 1
    while os.path.exists(dest):
        dest = "%s(%d)%s" % (stem, n, ext)
        n += 1
    return dest


def _to_trash(path):
    """删除到回收站（send2trash 懒加载，便于测试替换）。"""
    from send2trash import send2trash
    send2trash(path)


def _cap(text, limit=1500):
    if len(text) <= limit:
        return text
    return text[:limit] + "\n…（已截断，共 %d 字符）" % len(text)


# ════════ 1. 按扩展名分类 ════════

def _ext_group_name(path):
    ext = os.path.splitext(path)[1].lower()
    return ext.lstrip(".") or "无扩展名"


def _run_classify_by_ext(ctx):
    out_dir = str(ctx.params.get("out_dir", "") or "").strip()
    if not out_dir:
        for p in ctx.paths:
            ctx.fail(p, "请先选择输出目录参数")
        return
    recursive = _bool_param(ctx, "recursive", False)
    move = str(ctx.params.get("mode", "copy")) == "move"
    undo = RunUndo(ctx, "按扩展名分类" + ("（移动）" if move else ""))
    moved_pairs, created = [], []
    groups = {}
    for folder in ctx.paths:
        ctx.check_cancel()
        if not os.path.isdir(folder):
            ctx.skip(folder, "不是文件夹")
            continue
        for f in collect_files([folder], recursive=recursive):
            groups.setdefault(_ext_group_name(f), []).append(f)
    for gname, files in groups.items():
        gdir = os.path.join(out_dir, gname)
        try:
            os.makedirs(gdir, exist_ok=True)
        except OSError as e:
            for f in files:
                ctx.fail(f, "创建分组目录失败: %s" % e)
            continue
        for f in files:
            ctx.check_cancel()
            dest = _unique_dest(os.path.join(gdir, os.path.basename(f)))
            try:
                if move:
                    shutil.move(f, dest)
                    moved_pairs.append((f, dest))
                else:
                    shutil.copy2(f, dest)
                    created.append(dest)
            except OSError as e:
                ctx.fail(f, "%s失败: %s" % ("移动" if move else "复制", e))
                continue
            ctx.ok(f, "→ %s/%s/%s" % (os.path.basename(out_dir), gname,
                                      os.path.basename(dest)))
    if moved_pairs:
        ctx.undo_op = UndoOp("按扩展名分类（还原 %d 个文件位置）" % len(moved_pairs),
                             action="rename", pairs=moved_pairs)
    elif created:
        ctx.undo_op = UndoOp("按扩展名分类（删除 %d 个新建副本）" % len(created),
                             action="delete", pairs=[(None, p) for p in created])
    undo.finalize(changed=False)  # 撤销账本已手工登记


# ════════ 2/3. 文件/文件夹复制到一起 ════════

def _run_gather_files(ctx):
    out_dir = str(ctx.params.get("out_dir", "") or "").strip()
    if not out_dir:
        for p in ctx.paths:
            ctx.fail(p, "请先选择输出目录参数")
        return
    undo = RunUndo(ctx, "文件归集复制")
    for path in ctx.paths:
        ctx.check_cancel()
        if not os.path.isfile(path):
            ctx.skip(path, "不是文件")
            continue
        dest = _unique_dest(os.path.join(out_dir, os.path.basename(path)))
        try:
            os.makedirs(out_dir, exist_ok=True)
            shutil.copy2(path, dest)
        except OSError as e:
            ctx.fail(path, "复制失败: %s" % e)
            continue
        undo.created(dest)
        ctx.ok(path, "→ %s" % os.path.basename(dest))
    undo.finalize()


def _run_gather_folders(ctx):
    out_dir = str(ctx.params.get("out_dir", "") or "").strip()
    if not out_dir:
        for p in ctx.paths:
            ctx.fail(p, "请先选择输出目录参数")
        return
    undo = RunUndo(ctx, "文件夹归集合并")
    for path in ctx.paths:
        ctx.check_cancel()
        if not os.path.isdir(path):
            ctx.skip(path, "不是文件夹")
            continue
        dest = _unique_dir(out_dir, os.path.basename(path) or path)
        try:
            os.makedirs(out_dir, exist_ok=True)
            shutil.copytree(path, dest)
        except (OSError, shutil.Error) as e:
            ctx.fail(path, "复制失败: %s" % e)
            continue
        undo.created(dest)
        ctx.ok(path, "→ %s（递归含 %d 个文件）"
               % (os.path.basename(dest),
                  sum(len(ns) for _r, _d, ns in os.walk(dest))))
    undo.finalize()


# ════════ 4. 复制到多个位置 ════════

def _split_out_dirs(raw):
    return [ln.strip() for ln in str(raw or "").replace(";", "\n").splitlines()
            if ln.strip()]


def _run_copy_to_many(ctx):
    targets = _split_out_dirs(ctx.params.get("out_dirs", ""))
    if not targets:
        for p in ctx.paths:
            ctx.fail(p, "请在参数中填写目标目录（每行一个）")
        return
    undo = RunUndo(ctx, "复制到多个位置")
    for path in ctx.paths:
        ctx.check_cancel()
        if not os.path.exists(path):
            ctx.skip(path, "路径不存在")
            continue
        for t in targets:
            if not os.path.isdir(t):
                ctx.skip(path, "目标目录不存在: %s" % t)
                continue
            dest = _unique_dest(os.path.join(t, os.path.basename(path) or path))
            try:
                if os.path.isdir(path):
                    shutil.copytree(path, dest)
                else:
                    shutil.copy2(path, dest)
            except (OSError, shutil.Error) as e:
                ctx.fail(path, "复制到 %s 失败: %s" % (os.path.basename(t), e))
                continue
            undo.created(dest)
            ctx.ok(path, "→ %s" % dest)
    undo.finalize()


# ════════ 5/7. Excel 导入（复制 / 创建路径） ════════

_HEADER_KEYWORDS = ("路径", "源", "目标", "目录", "文件夹", "文件", "path",
                    "src", "source", "dst", "dest", "target")


def _looks_like_header(cells):
    """表头自动识别：首行单元格命中路径/源/目标等关键词即视为表头。"""
    return any(any(k in c.lower() for k in _HEADER_KEYWORDS) for c in cells if c)


def _run_copy_from_excel(ctx):
    excel = str(ctx.params.get("excel_path", "") or "").strip()
    if not excel:
        ctx.fail("(参数)", "请先选择 Excel 文件（A列=源路径, B列=目标路径）")
        return
    try:
        rows = read_table(excel)
    except Exception as e:
        ctx.fail(excel, "读取 Excel 失败: %s" % e)
        return
    data = rows[1:] if (rows and _looks_like_header(rows[0])) else rows
    pairs = [(r[0].strip(), r[1].strip()) for r in data
             if len(r) >= 2 and r[0].strip() and r[1].strip()]
    if not pairs:
        ctx.fail(excel, "Excel 中没有有效的 源路径/目标路径 数据（A、B 两列）")
        return
    undo = RunUndo(ctx, "Excel 导入复制")
    for src, dst in pairs:
        ctx.check_cancel()
        if not os.path.exists(src):
            ctx.skip(src, "源路径不存在（可在 Excel 中修正）")
            continue
        dest = _unique_dest(dst)
        try:
            os.makedirs(os.path.dirname(dest) or ".", exist_ok=True)
            if os.path.isdir(src):
                shutil.copytree(src, dest)
            else:
                shutil.copy2(src, dest)
        except (OSError, shutil.Error) as e:
            ctx.fail(src, "复制失败: %s" % e)
            continue
        undo.created(dest)
        ctx.ok(src, "→ %s" % dest)
    undo.finalize()


def _run_create_from_excel(ctx):
    excel = str(ctx.params.get("excel_path", "") or "").strip()
    if not excel:
        ctx.fail("(参数)", "请先选择 Excel 文件（A列=要创建的路径）")
        return
    ptype = str(ctx.params.get("path_type", "auto"))
    try:
        rows = read_table(excel)
    except Exception as e:
        ctx.fail(excel, "读取 Excel 失败: %s" % e)
        return
    data = rows[1:] if (rows and _looks_like_header(rows[0])) else rows
    paths = [r[0].strip() for r in data if r and r[0].strip()]
    if not paths:
        ctx.fail(excel, "Excel 中没有有效的路径数据（A 列）")
        return
    undo = RunUndo(ctx, "Excel 导入创建路径")
    created = []
    for raw in paths:
        ctx.check_cancel()
        path = os.path.normpath(raw)
        if os.path.exists(path):
            ctx.skip(path, "已存在，跳过")
            continue
        is_file = (ptype == "file" or
                   (ptype == "auto" and os.path.basename(path).find(".") > 0))
        try:
            parent = os.path.dirname(path) or "."
            if parent and not os.path.isdir(parent):
                os.makedirs(parent, exist_ok=True)
                created.append(parent)
            if is_file:
                with open(path, "w", encoding="utf-8"):
                    pass
            else:
                os.makedirs(path, exist_ok=True)
            created.append(path)
        except OSError as e:
            ctx.fail(path, "创建失败: %s" % e)
            continue
        ctx.ok(path, "已创建%s" % ("文件" if is_file else "文件夹"))
    if created:
        ctx.undo_op = UndoOp("Excel 导入创建路径（删除 %d 个新建项）" % len(created),
                             action="delete", pairs=[(None, p) for p in created])


# ════════ 6. 给文件创建同名文件夹 ════════

def _run_create_same_name_folder(ctx):
    for path in ctx.paths:
        ctx.check_cancel()
        if not os.path.isfile(path):
            ctx.skip(path, "不是文件")
            continue
        parent = os.path.dirname(path) or "."
        stem = os.path.splitext(os.path.basename(path))[0] or os.path.basename(path)
        folder = _unique_dir(parent, stem)
        dest = os.path.join(folder, os.path.basename(path))
        try:
            os.makedirs(folder)
            shutil.move(path, dest)
        except OSError as e:
            ctx.fail(path, "创建/移动失败: %s" % e)
            continue
        ctx.undo_op = UndoOp("同名文件夹归档（还原 %s）" % os.path.basename(path),
                             action="rename", pairs=[(path, dest)])
        ctx.ok(path, "→ %s/%s/%s" % (os.path.basename(parent), stem,
                                     os.path.basename(path)))


# ════════ 8/9. 删除文件 / 文件夹 ════════

def _run_delete(ctx, want_dirs):
    preview = _bool_param(ctx, "preview_only", False)
    permanent = _bool_param(ctx, "permanent", False)
    verb = "彻底删除" if permanent else "移入回收站"
    for path in ctx.paths:
        ctx.check_cancel()
        is_dir = os.path.isdir(path) and not os.path.islink(path)
        if os.path.isdir(path) != is_dir:  # 悬空链接等异常
            ctx.skip(path, "路径异常，跳过")
            continue
        if is_dir != want_dirs:
            ctx.skip(path, "不是%s" % ("文件夹" if want_dirs else "文件"))
            continue
        if not os.path.exists(path):
            ctx.skip(path, "路径不存在")
            continue
        if preview:
            ctx.ok(path, "预览：将%s（未执行）" % verb)
            continue
        try:
            if permanent:
                if is_dir:
                    shutil.rmtree(path)
                else:
                    os.remove(path)
            else:
                _to_trash(path)
        except OSError as e:
            ctx.fail(path, "删除失败: %s" % e)
            continue
        ctx.ok(path, "已%s%s" % (verb, "" if permanent else "（可从回收站还原）"))


def _run_delete_files(ctx):
    _run_delete(ctx, want_dirs=False)


def _run_delete_folders(ctx):
    _run_delete(ctx, want_dirs=True)


# ════════ 10/11. 正则测试 / 正则生成器 ════════

_MAX_MATCHES = 50


def _parse_flags(spec):
    flags = 0
    for ch in str(spec or "").strip().replace(",", ""):
        if ch in "imsxa":
            if ch == "a":
                flags |= re.A
            else:
                flags |= getattr(re, ch.upper())
        elif not ch.isspace():
            return None
    return flags


def _format_matches(pattern, text, flags, replace):
    lines = []
    count = 0
    for m in re.finditer(pattern, text, flags):
        count += 1
        if count > _MAX_MATCHES:
            lines.append("…（超过 %d 处，仅显示前 %d 处）" % (_MAX_MATCHES, _MAX_MATCHES))
            break
        row = "%d. 「%s」 位置 %d-%d" % (count, m.group(0), m.start(), m.end())
        if m.groups():
            row += " · 分组: " + ", ".join(
                "G%d=%s" % (i + 1, g if g is not None else "未匹配")
                for i, g in enumerate(m.groups()))
        if m.groupdict():
            row += " · 命名: " + ", ".join(
                "%s=%s" % (k, v if v is not None else "未匹配")
                for k, v in m.groupdict().items())
        lines.append(row)
    if count == 0:
        lines.append("无匹配")
    if replace is not None:
        after = re.sub(pattern, replace, text, flags=flags)
        lines.append("替换预览（%s → %s）:\n%s"
                     % (pattern, replace if replace else "（空）", _cap(after, 600)))
    return "\n".join(lines)


def _run_regex_test(ctx):
    pattern = str(ctx.params.get("pattern", "") or "")
    text = str(ctx.params.get("test_text", "") or "")
    replace = ctx.params.get("replace_with")
    flags = _parse_flags(ctx.params.get("flags", ""))
    if flags is None:
        ctx.fail("(参数)", "正则 flags 只能包含 i m s x a")
        return
    try:
        re.compile(pattern, flags)
    except re.error as e:
        ctx.fail("(参数)", "正则表达式无效: %s" % e)
        return
    ctx.ok("(正则)", _format_matches(pattern, text, flags,
                                     "" if replace is None else str(replace)))


# 正则生成器积木参数
CLASS_CHOICES = [
    ("", "不使用"),
    (".", "任意字符（.）"),
    (r"\d", r"数字（\d）"),
    (r"\w", r"字母数字下划线（\w）"),
    (r"\s", r"空白（\s）"),
    ("[a-zA-Z]", "任意字母（[a-zA-Z]）"),
    ("[A-Z]", "大写字母（[A-Z]）"),
    ("[a-z]", "小写字母（[a-z]）"),
    ("__custom__", "自定义（填下方输入框）"),
]
QUANT_CHOICES = [
    ("", "无（出现一次）"),
    ("?", "零次或一次（?）"),
    ("*", "零次或多次（*）"),
    ("+", "一次或多次（+）"),
    ("{n}", "恰好 n 次（{n}）"),
    ("{n,}", "至少 n 次（{n,}）"),
    ("{n,m}", "n 到 m 次（{n,m}）"),
]
GROUP_CHOICES = [
    ("", "不分组"),
    ("()", "捕获组（…）"),
    ("(?P<n>)", "命名组（?P<名>…）"),
    ("(?:)", "非捕获组（?:…）"),
]
ANCHOR_CHOICES = [("", "不使用"), ("^", "文本开头（^）"), (r"\b", "单词边界（\b）")]
END_ANCHOR_CHOICES = [("", "不使用"), ("$", "文本结尾（$）"), (r"", "单词边界（）")]


def build_regex(p):
    """由积木参数 dict 拼装正则。返回 (pattern, err)。纯函数，便于测试。

    拼接顺序：字面量+字符类 → 量词（直接跟在其后，作用于末尾元素） →
    分组 → 「或」 → 锚点。需对多字符单元整体重复时用自定义字符类。
    """
    literal = str(p.get("literal", "") or "")
    cls = str(p.get("char_class", "") or "")
    if cls == "__custom__":
        cls = str(p.get("custom_class", "") or "")
    if not literal and not cls:
        return None, "至少填写字面量或选择字符类"
    content = literal + cls
    quant = str(p.get("quantifier", "") or "")
    if quant in ("{n}", "{n,}", "{n,m}"):
        n = int(str(p.get("quant_n", "") or "0").strip() or 0)
        if quant == "{n}":
            quant = "{%d}" % n
        elif quant == "{n,}":
            quant = "{%d,}" % n
        else:
            m = int(str(p.get("quant_m", "") or "0").strip() or 0)
            quant = "{%d,%d}" % (n, max(n, m))
    if quant:
        content += quant
    group = str(p.get("group", "") or "")
    if group == "()":
        content = "(%s)" % content
    elif group == "(?P<n>)":
        name = str(p.get("group_name", "") or "").strip() or "g"
        content = "(?P<%s>%s)" % (name, content)
    elif group == "(?:)":
        content = "(?:%s)" % content
    alt = str(p.get("alternation", "") or "").strip()
    if alt:
        content = "(?:%s|%s)" % (content, alt)
    pattern = str(p.get("anchor_start", "") or "") + content + \
        str(p.get("anchor_end", "") or "")
    return pattern, None


def _run_regex_builder(ctx):
    pattern, err = build_regex(ctx.params)
    if err:
        ctx.fail("(参数)", err)
        return
    flags = _parse_flags(ctx.params.get("flags", ""))
    if flags is None:
        ctx.fail("(参数)", "正则 flags 只能包含 i m s x a")
        return
    try:  # 积木拼出的正则也可能无效（如自定义类自带量词），明确报错不崩
        re.compile(pattern, flags)
    except re.error as e:
        ctx.fail("(参数)", "拼装出的正则表达式无效: %s\n生成的正则: %s" % (e, pattern))
        return
    text = str(ctx.params.get("test_text", "") or "")
    replace = ctx.params.get("replace_with")
    detail = "生成的正则: %s\n\n%s" % (
        pattern,
        _format_matches(pattern, text, flags,
                        "" if replace is None else str(replace)))
    ctx.ok("(正则)", _cap(detail, 2000))


# ════════ 12. 我的 IP 地址 ════════

_EXTERNAL_IP_APIS = [
    ("ipify", "https://api.ipify.org"),
    ("ip.sb", "https://api.ip.sb/ip"),
]


def _internal_ips():
    ips = []
    try:
        for info in socket.getaddrinfo(socket.gethostname(), None):
            ip = info[4][0]
            if ":" not in ip and not ip.startswith("127.") and ip not in ips:
                ips.append(ip)
    except OSError:
        pass
    try:  # UDP 连接不发包，仅取本机出口路由 IP
        s = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)
        try:
            s.connect(("8.8.8.8", 80))
            ip = s.getsockname()[0]
            if ip not in ips:
                ips.insert(0, ip)
        finally:
            s.close()
    except OSError:
        pass
    return ips


def _external_ip():
    """依次尝试公共 API，全部失败抛 OSError。"""
    last_err = None
    for name, url in _EXTERNAL_IP_APIS:
        try:
            req = urllib.request.Request(url, headers={"User-Agent": "curl/8.0"})
            with urllib.request.urlopen(req, timeout=5) as resp:
                ip = resp.read().decode("utf-8", "replace").strip()
            if ip:
                return ip, name
        except Exception as e:
            last_err = e
    raise OSError(str(last_err) if last_err else "外网查询失败")


def _run_my_ip(ctx):
    lines = ["内网 IP: " + ("、".join(_internal_ips()) or "（未获取到）")]
    try:
        ip, src = _external_ip()
        lines.append("外网 IP: %s（来源 %s）" % (ip, src))
    except OSError as e:
        lines.append("外网 IP: 查询失败（%s）——离线或网络受限时仅显示内网 IP" % e)
    ctx.ok("(本机)", "\n".join(lines))


# ════════ 13. 系统剪贴板处理 ════════

def _process_clipboard_text(text, trim, collapse, pattern, replace, case):
    """规则链：去首尾空白 → 合并连续空白 → 正则替换 → 大小写。纯函数。"""
    if trim:
        text = text.strip()
    if collapse:
        text = re.sub(r"[ \t]+", " ", text)
    if pattern:
        try:
            text = re.sub(pattern, replace or "", text)
        except re.error as e:
            return None, "正则表达式无效: %s" % e
    if case == CASE_UPPER:
        text = text.upper()
    elif case == CASE_LOWER:
        text = text.lower()
    elif case == CASE_TITLE:
        text = text.title()
    return text, None


CLIPBOARD_CASE_CHOICES = [
    (CASE_NONE, "不处理"),
    (CASE_UPPER, "全部大写"),
    (CASE_LOWER, "全部小写"),
    (CASE_TITLE, "首字母大写"),
]


def _run_clipboard_process(ctx):
    try:
        import pyperclip
    except ImportError:
        ctx.fail("(剪贴板)", "需要 pyperclip：pip install pyperclip")
        return
    text, err = _process_clipboard_text(
        pyperclip.paste() or "",
        trim=_bool_param(ctx, "trim", True),
        collapse=_bool_param(ctx, "collapse_ws", False),
        pattern=str(ctx.params.get("regex", "") or "").strip(),
        replace=str(ctx.params.get("replacement", "") or ""),
        case=str(ctx.params.get("case", CASE_NONE)),
    )
    if err:
        ctx.fail("(参数)", err)
        return
    pyperclip.copy(text)
    ctx.ok("(剪贴板)", "已处理并写回剪贴板:\n%s" % _cap(text, 600))


# ════════ 14. JSON 编辑器 ════════

JSON_ACTIONS = [("check", "校验"), ("format", "格式化"),
                ("minify", "压缩"), ("sort", "键排序")]


def _json_process(text, action, indent):
    """返回 (结果文本或 None, 错误信息或 None)。错误带行列号。"""
    try:
        obj = json.loads(text)
    except json.JSONDecodeError as e:
        return None, "第 %d 行第 %d 列: %s" % (e.lineno, e.colno, e.msg)
    if action == "check":
        return "JSON 有效（%s）" % ("数组，%d 项" % len(obj)
                                   if isinstance(obj, list) else
                                   "对象，%d 个键" % len(obj)
                                   if isinstance(obj, dict) else
                                   type(obj).__name__), None
    if action == "minify":
        return json.dumps(obj, ensure_ascii=False,
                          separators=(",", ":")), None
    if action == "sort":
        return json.dumps(obj, ensure_ascii=False,
                          sort_keys=True, indent=indent), None
    return json.dumps(obj, ensure_ascii=False, indent=indent), None


def _run_json_editor(ctx):
    text = str(ctx.params.get("json_text", "") or "")
    action = str(ctx.params.get("action", "format"))
    indent = max(0, _int_param(ctx, "indent", 2))
    result, err = _json_process(text, action, indent)
    if err:
        ctx.fail("(JSON)", err)
        return
    ctx.ok("(JSON)", _cap(result, 2000))


# ════════ 15. 文本差异对比 ════════

def _text_diff(a, b, context):
    """返回 (diff 文本, 统计)。纯函数。"""
    al, bl = a.splitlines(), b.splitlines()
    sm = difflib.SequenceMatcher(None, al, bl)
    same = added = removed = 0
    for tag, i1, i2, j1, j2 in sm.get_opcodes():
        if tag == "equal":
            same += i2 - i1
        elif tag == "insert":
            added += j2 - j1
        elif tag == "delete":
            removed += i2 - i1
        elif tag == "replace":
            added += j2 - j1
            removed += i2 - i1
    diff = "\n".join(difflib.unified_diff(
        al, bl, fromfile="文本A", tofile="文本B", lineterm="", n=context))
    return diff, "相同 %d 行 · 新增 %d 行 · 删除 %d 行" % (same, added, removed)


def _run_text_diff(ctx):
    a = str(ctx.params.get("text_a", "") or "")
    b = str(ctx.params.get("text_b", "") or "")
    context = max(0, _int_param(ctx, "context", 3))
    diff, stats = _text_diff(a, b, context)
    ctx.ok("(对比)", "统计: %s\n\n%s" % (stats, _cap(diff or "（两段文本完全相同）", 2000)))


# ════════ 注册 ════════

register(Feature(
    id="classify_by_ext",
    name="按扩展名分类",
    category=CATEGORY,
    desc="将所选文件夹中的文件按扩展名分组复制/移动到输出目录（如 .txt → 输出目录/txt/），"
         "无扩展名文件归入「无扩展名」分组；重名自动加 (1) (2) 后缀。",
    input_mode=MODE_FOLDERS,
    params=[
        Param("out_dir", "输出目录", PARAM_FOLDER, ""),
        Param("recursive", "包含子文件夹", PARAM_BOOL, False),
        Param("mode", "处理方式", PARAM_CHOICE, "copy",
              options=[("copy", "复制"), ("move", "移动")]),
    ],
    run=_run_classify_by_ext,
))

register(Feature(
    id="gather_files_to_one",
    name="将不同位置的文件复制到一起",
    category=CATEGORY,
    desc="把所选的多个文件（可来自不同目录）统一复制到一个输出文件夹中，重名自动避让。",
    input_mode=MODE_FILES,
    params=[Param("out_dir", "输出目录", PARAM_FOLDER, "")],
    run=_run_gather_files,
))

register(Feature(
    id="gather_folders_to_one",
    name="将不同位置的文件夹合并到一起",
    category=CATEGORY,
    desc="把所选的多个文件夹（可来自不同位置）整体复制到一个输出文件夹下，"
         "与已有文件夹重名时自动加后缀，不覆盖任何内容。",
    input_mode=MODE_FOLDERS,
    params=[Param("out_dir", "输出目录", PARAM_FOLDER, "")],
    run=_run_gather_folders,
))

register(Feature(
    id="copy_to_many",
    name="将文件或文件夹复制到多个位置",
    category=CATEGORY,
    desc="把所选文件/文件夹批量复制到多个目标目录；目标目录每行填一个"
         "（也可用分号分隔），不存在的目标目录跳过并在结果中说明。",
    input_mode=MODE_BOTH,
    params=[Param("out_dirs", "目标目录（每行一个）", PARAM_TEXTAREA, "")],
    run=_run_copy_to_many,
))

register(Feature(
    id="copy_from_excel",
    name="导入 Excel 复制文件或文件夹",
    category=CATEGORY,
    desc="根据 Excel 清单批量复制：A 列=源路径，B 列=目标路径；文件/文件夹均可。"
         "首行若为表头（含「路径/源/目标」等字样）自动跳过；目标已存在时自动加后缀。",
    input_mode=MODE_PARAMS,
    params=[Param("excel_path", "Excel 文件", PARAM_FILE, "")],
    run=_run_copy_from_excel,
))

register(Feature(
    id="create_same_name_folder",
    name="给文件创建同名文件夹",
    category=CATEGORY,
    desc="在文件同级目录创建同名文件夹并把文件移入，如 d:\\test\\a.txt → "
         "d:\\test\\a\\a.txt；同名文件夹已存在时自动加 (1) 后缀。可撤销。",
    input_mode=MODE_FILES,
    params=[],
    run=_run_create_same_name_folder,
))

register(Feature(
    id="create_from_excel",
    name="导入 Excel 创建文件或文件夹",
    category=CATEGORY,
    desc="根据 Excel A 列的路径批量创建：自动模式按文件名是否含扩展名判断建文件还是"
         "文件夹，也可强制指定；父目录自动逐级创建，已存在的路径跳过。",
    input_mode=MODE_PARAMS,
    params=[
        Param("excel_path", "Excel 文件", PARAM_FILE, ""),
        Param("path_type", "创建类型", PARAM_CHOICE, "auto",
              options=[("auto", "自动判断（含扩展名=文件）"),
                       ("folder", "全部为文件夹"),
                       ("file", "全部为文件")]),
    ],
    run=_run_create_from_excel,
))

register(Feature(
    id="delete_files",
    name="删除文件",
    category=CATEGORY,
    desc="批量删除所选文件；默认移入系统回收站（安全，可还原），可勾选彻底删除；"
         "可先勾选「仅预览」查看删除清单而不执行。本操作不记入撤销（回收站即安全网）。",
    input_mode=MODE_FILES,
    params=[
        Param("preview_only", "仅预览不删除", PARAM_BOOL, False),
        Param("permanent", "彻底删除（不进回收站）", PARAM_BOOL, False),
    ],
    run=_run_delete_files,
))

register(Feature(
    id="delete_folders",
    name="删除文件夹",
    category=CATEGORY,
    desc="批量删除所选文件夹（含全部内容）；默认移入系统回收站（安全，可还原），"
         "可勾选彻底删除；可先勾选「仅预览」查看删除清单而不执行。不记入撤销。",
    input_mode=MODE_FOLDERS,
    params=[
        Param("preview_only", "仅预览不删除", PARAM_BOOL, False),
        Param("permanent", "彻底删除（不进回收站）", PARAM_BOOL, False),
    ],
    run=_run_delete_folders,
))

register(Feature(
    id="regex_test",
    name="正则表达式测试",
    category=CATEGORY,
    desc="运行正则表达式查看全部匹配、分组、命名组与替换预览；flags 可组合 i m s x a。"
         "正则无效时给出明确报错。",
    input_mode=MODE_PARAMS,
    params=[
        Param("pattern", "正则表达式", PARAM_TEXT, ""),
        Param("flags", "flags（如 im）", PARAM_TEXT, ""),
        Param("test_text", "测试文本", PARAM_TEXTAREA, ""),
        Param("replace_with", "替换为（用于替换预览，空=删除匹配）", PARAM_TEXT, ""),
    ],
    run=_run_regex_test,
))

register(Feature(
    id="regex_builder",
    name="正则表达式可视化生成器",
    category=CATEGORY,
    desc="用结构化积木（字面量/字符类/量词/分组/锚点/或）拼装正则表达式并立即测试。"
         "工具级积木拼装（非图形拖拽界面），生成结果可直接复制到其它功能使用。",
    input_mode=MODE_PARAMS,
    params=[
        Param("anchor_start", "开头锚点", PARAM_CHOICE, "", options=ANCHOR_CHOICES),
        Param("literal", "字面量", PARAM_TEXT, ""),
        Param("char_class", "字符类", PARAM_CHOICE, "", options=CLASS_CHOICES),
        Param("custom_class", "自定义字符类（选「自定义」时生效）", PARAM_TEXT, ""),
        Param("quantifier", "量词", PARAM_CHOICE, "", options=QUANT_CHOICES),
        Param("quant_n", "量词 n", PARAM_INT, 1),
        Param("quant_m", "量词 m", PARAM_INT, 3),
        Param("group", "分组", PARAM_CHOICE, "", options=GROUP_CHOICES),
        Param("group_name", "命名组名称", PARAM_TEXT, ""),
        Param("alternation", "「或」另一分支（整体 A|B）", PARAM_TEXT, ""),
        Param("anchor_end", "结尾锚点", PARAM_CHOICE, "", options=END_ANCHOR_CHOICES),
        Param("flags", "flags（如 im）", PARAM_TEXT, ""),
        Param("test_text", "测试文本", PARAM_TEXTAREA, ""),
        Param("replace_with", "替换为（用于替换预览）", PARAM_TEXT, ""),
    ],
    run=_run_regex_builder,
))

register(Feature(
    id="my_ip",
    name="我的 IP 地址",
    category=CATEGORY,
    desc="查看本机内网 IP（网卡枚举+默认路由）与外网 IP（ipify/ip.sb 公共 API 依次"
         "尝试）；离线或网络受限时仅返回内网 IP 并明确标注外网查询失败。",
    input_mode=MODE_PARAMS,
    params=[],
    run=_run_my_ip,
))

register(Feature(
    id="clipboard_process",
    name="系统剪贴板处理",
    category=CATEGORY,
    desc="读取剪贴板内容，按规则链（去首尾空白→合并连续空白→正则替换→大小写）处理后"
         "写回剪贴板，粘贴即得处理后的内容。单次处理版；常驻自动监听由界面层循环调用"
         "本功能实现（工具本身不驻留后台）。",
    input_mode=MODE_PARAMS,
    params=[
        Param("trim", "去首尾空白", PARAM_BOOL, True),
        Param("collapse_ws", "合并连续空白", PARAM_BOOL, False),
        Param("regex", "正则替换（匹配删除/替换）", PARAM_TEXT, ""),
        Param("replacement", "替换为", PARAM_TEXT, ""),
        Param("case", "大小写", PARAM_CHOICE, CASE_NONE,
              options=CLIPBOARD_CASE_CHOICES),
    ],
    run=_run_clipboard_process,
))

register(Feature(
    id="json_editor",
    name="JSON 编辑器",
    category=CATEGORY,
    desc="JSON 校验/格式化/压缩/键排序；解析错误给出精确行号列号。结果可直接复制。",
    input_mode=MODE_PARAMS,
    params=[
        Param("json_text", "JSON 文本", PARAM_TEXTAREA, ""),
        Param("action", "操作", PARAM_CHOICE, "format", options=JSON_ACTIONS),
        Param("indent", "缩进空格数", PARAM_INT, 2),
    ],
    run=_run_json_editor,
))

register(Feature(
    id="text_diff",
    name="文本差异对比",
    category=CATEGORY,
    desc="对比两段文本，输出 unified diff 与行级统计（相同/新增/删除行数）。",
    input_mode=MODE_PARAMS,
    params=[
        Param("text_a", "文本 A", PARAM_TEXTAREA, ""),
        Param("text_b", "文本 B", PARAM_TEXTAREA, ""),
        Param("context", "上下文行数", PARAM_INT, 3),
    ],
    run=_run_text_diff,
))
