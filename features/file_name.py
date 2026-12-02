"""B1 批次 —— 「文件名称」分类 7 个功能（对标 wodeabc /FILE_NAME_TAB）。

1. 按规则修改文件名称（不含扩展名）
2. 导入 Excel 替换文件名称（含扩展名）
3. 按规则修改文件夹名称
4. 导入 Excel 替换文件夹名称
5. 编排文件序号
6. 编排文件夹序号
7. 按规则修改文件扩展名（纯改名，非格式转换）
"""

import os

from core import rules as R
from core.export import read_table
from core.undo import UndoOp
from features.registry import (
    Feature, Param, register,
    MODE_FILES, MODE_FOLDERS,
    PARAM_TEXT, PARAM_INT, PARAM_BOOL, PARAM_CHOICE, PARAM_FILE,
    collect_files, collect_folders, unique_rename,
)

CATEGORY = "文件名称"

# 参数默认值
_P_FIND = Param("find", "查找内容", PARAM_TEXT, "", help="要查找的文字；正则模式填表达式")
_P_REPLACE = Param("replace", "替换为", PARAM_TEXT, "", help="替换成的文字，留空即删除")
_P_MODE = Param("mode", "匹配模式", PARAM_CHOICE, "exact",
                options=[("exact", "精确查找"), ("fuzzy", "模糊查找(不区分大小写)"),
                         ("regex", "正则表达式")])
_P_REGEX_REF = Param("regex_ref", "替换串启用正则引用($1)", PARAM_BOOL, False,
                     help="正则模式下，替换串中 $1 代表第 1 个捕获组")
_P_APPLY_EXT = Param("apply_ext", "同时作用于扩展名", PARAM_BOOL, False,
                     help="勾选后查找替换也会处理扩展名部分")


def _parse_replace_params(params):
    """从参数表单构造 ReplaceRule。返回 (rule, err)。"""
    rule = R.ReplaceRule(
        find=params.get("find", ""),
        replace=params.get("replace", ""),
        mode=params.get("mode", R.MODE_EXACT),
        use_regex_in_replace=bool(params.get("regex_ref", False)),
    )
    return rule, rule.validate()


def _plan_renames(ctx, items, build_new):
    """items: [(path, current_name), ...]；build_new(path, name, n) -> 新名或 None(跳过)。
    先生成全部计划，检测同名冲突；执行通过 os.rename 并逐条上报。返回 (ok, fail, skip)。"""
    plan = []
    seen_targets = {}
    for n, (path, name) in enumerate(items):
        ctx.check_cancel()
        try:
            new_name = build_new(path, name, n)
        except Exception as e:
            ctx.fail(path, f"规则计算失败: {e}")
            continue
        if not new_name or new_name == name:
            ctx.skip(path, "名称未变化")
            continue
        folder = os.path.dirname(path)
        target = os.path.join(folder, new_name)
        if os.path.exists(target) and target != path:
            ctx.skip(path, f"目标名已存在: {new_name}")
            continue
        if target in seen_targets:
            ctx.skip(path, f"与 {seen_targets[target]} 的目标名重复: {new_name}")
            continue
        seen_targets[target] = name
        plan.append((path, target))

    op = UndoOp(f"{ctx.params.get('_op_desc', '批量重命名')}（{len(plan)} 项）",
                action="rename", pairs=plan)
    for old, new in plan:
        ctx.check_cancel()
        try:
            os.rename(old, new)
            ctx.ok(new, f"{os.path.basename(old)} → {os.path.basename(new)}")
        except OSError as e:
            ctx.fail(old, str(e))
    op.desc = f"{ctx.params.get('_op_desc', '批量重命名')}（成功 {sum(1 for r in ctx.results if r.status == '成功')} 项）"
    if any(r.status == "成功" for r in ctx.results):
        ctx.undo_op = op
    return ctx.summary()


# ════════ 1. 按规则修改文件名称（不含扩展名） ════════

def _run_modify_file_name(ctx):
    rule, err = _parse_replace_params(ctx.params)
    if err:
        ctx.fail("(规则)", err)
        return
    apply_ext = bool(ctx.params.get("apply_ext", False))

    def build_new(path, name, n):
        stem, ext = os.path.splitext(name)
        new_stem = rule.apply(stem)
        new_stem = R.apply_case(new_stem, ctx.params.get("case", R.CASE_NONE))
        if apply_ext:
            ext = rule.apply(ext)
        return new_stem + ext

    _plan_renames(ctx, [(p, os.path.basename(p))
                        for p in _iter_files(ctx)], build_new)


def _iter_files(ctx):
    """把 ctx.paths 展开为文件列表（文件夹则取其中直接子文件）。"""
    out = []
    for p in ctx.paths:
        if os.path.isfile(p):
            out.append(p)
        elif os.path.isdir(p):
            out.extend(collect_files([p], recursive=False))
    return out


register(Feature(
    id="modify_file_name",
    name="按规则修改文件名称",
    category=CATEGORY,
    desc="批量修改所有文件的文件名，注意：这里不包含扩展名",
    input_mode=MODE_FILES,
    params=[_P_FIND, _P_REPLACE, _P_MODE, _P_REGEX_REF,
            Param("case", "大小写处理", PARAM_CHOICE, R.CASE_NONE,
                  options=[(R.CASE_NONE, "不处理"), (R.CASE_UPPER, "全部大写"),
                           (R.CASE_LOWER, "全部小写"), (R.CASE_TITLE, "首字母大写")]),
            _P_APPLY_EXT],
    run=_run_modify_file_name,
))


# ════════ 2. 导入 Excel 替换文件名称（包含扩展名） ════════

def _run_modify_file_name_from_excel(ctx):
    excel = ctx.params.get("excel_path", "")
    if not excel:
        ctx.fail("(参数)", "请先选择 Excel 文件（A列=现有路径, B列=新名称，第1行为表头）")
        return
    try:
        rows = read_table(excel)
    except Exception as e:
        ctx.fail(excel, f"读取 Excel 失败: {e}")
        return
    pairs = []
    for row in rows[1:]:  # 跳过表头
        if len(row) >= 2 and row[0].strip() and row[1].strip():
            pairs.append((row[0].strip(), row[1].strip()))
    if not pairs:
        ctx.fail(excel, "Excel 中没有有效的路径/新名称数据（需 A、B 两列，首行表头）")
        return
    mapping = {old: new for old, new in pairs}

    def build_new(path, name, n):
        key = os.path.abspath(path)
        # 精确匹配绝对路径；退化尝试原样文本匹配
        for cand in (key, path):
            if cand in mapping:
                return os.path.basename(mapping[cand])
        return None

    items = []
    for old, _new in pairs:
        if os.path.isfile(old):
            items.append((old, os.path.basename(old)))
        else:
            ctx.skip(old, "路径不存在或不是文件（可在 Excel 中修正）")
    _plan_renames(ctx, items, build_new)


register(Feature(
    id="modify_file_name_from_excel",
    name="导入 Excel 替换文件名称（包含扩展名）",
    category=CATEGORY,
    desc="根据现有的路径和新名称来批量修改，您可以先在 Excel 中整理好新文件名，再批量解析并修改",
    input_mode=MODE_FILES,
    params=[Param("excel_path", "Excel 文件", PARAM_FILE, "",
                  help="A列=现有完整路径，B列=新名称（含扩展名），第1行表头")],
    run=_run_modify_file_name_from_excel,
))


# ════════ 3. 按规则修改文件夹名称 ════════

def _run_modify_folder_name(ctx):
    rule, err = _parse_replace_params(ctx.params)
    if err:
        ctx.fail("(规则)", err)
        return

    def build_new(path, name, n):
        new_name = rule.apply(name)
        new_name = R.apply_case(new_name, ctx.params.get("case", R.CASE_NONE))
        return new_name

    _plan_renames(ctx, [(p, os.path.basename(p))
                        for p in _iter_folders(ctx)], build_new)


def _iter_folders(ctx):
    out = []
    for p in ctx.paths:
        if os.path.isdir(p):
            out.extend(collect_folders([p]))
        # 选中的直接是子文件夹时也处理它本身
    if not out:
        # 允许直接选择若干文件夹路径处理其自身名称
        out = [p for p in ctx.paths if os.path.isdir(p)]
    return out


register(Feature(
    id="modify_folder_name",
    name="按规则修改文件夹名称",
    category=CATEGORY,
    desc="指定规则批量修改文件夹的名称，可以精确与模糊查找替换",
    input_mode=MODE_FOLDERS,
    params=[_P_FIND, _P_REPLACE, _P_MODE, _P_REGEX_REF,
            Param("case", "大小写处理", PARAM_CHOICE, R.CASE_NONE,
                  options=[(R.CASE_NONE, "不处理"), (R.CASE_UPPER, "全部大写"),
                           (R.CASE_LOWER, "全部小写"), (R.CASE_TITLE, "首字母大写")])],
    run=_run_modify_folder_name,
))


# ════════ 4. 导入 Excel 替换文件夹名称 ════════

def _run_modify_folder_name_from_excel(ctx):
    excel = ctx.params.get("excel_path", "")
    if not excel:
        ctx.fail("(参数)", "请先选择 Excel 文件（A列=文件夹现有路径, B列=新名称，第1行为表头）")
        return
    try:
        rows = read_table(excel)
    except Exception as e:
        ctx.fail(excel, f"读取 Excel 失败: {e}")
        return
    pairs = []
    for row in rows[1:]:
        if len(row) >= 2 and row[0].strip() and row[1].strip():
            pairs.append((row[0].strip(), row[1].strip()))
    if not pairs:
        ctx.fail(excel, "Excel 中没有有效的路径/新名称数据（需 A、B 两列，首行表头）")
        return
    mapping = {old: new for old, new in pairs}

    def build_new(path, name, n):
        key = os.path.abspath(path)
        for cand in (key, path):
            if cand in mapping:
                return mapping[cand]
        return None

    items = []
    for old, _new in pairs:
        if os.path.isdir(old):
            items.append((old, os.path.basename(old)))
        else:
            ctx.skip(old, "路径不存在或不是文件夹（可在 Excel 中修正）")
    _plan_renames(ctx, items, build_new)


register(Feature(
    id="modify_folder_name_from_excel",
    name="导入 Excel 替换文件夹名称",
    category=CATEGORY,
    desc="根据现有的路径和新名称来批量修改，您可以先在 Excel 中整理好新文件夹名，再批量解析并修改",
    input_mode=MODE_FILES,
    params=[Param("excel_path", "Excel 文件", PARAM_FILE, "",
                  help="A列=文件夹现有完整路径，B列=新名称，第1行表头")],
    run=_run_modify_folder_name_from_excel,
))


# ════════ 5. 编排文件序号 ════════

def _index_rule_from_params(params):
    ir = R.IndexRule(
        index_type=params.get("index_type", R.INDEX_NUMBER),
        position=params.get("index_position", "prefix"),
        start=int(params.get("start", 1) or 1),
        step=int(params.get("step", 1) or 1),
        padding=int(params.get("padding", 3) or 3),
        date_format=params.get("date_format", "%Y%m%d"),
        random_length=int(params.get("random_length", 6) or 6),
        separator=params.get("separator", "_") or "_",
    )
    return ir, ir.validate()


def _run_create_file_index(ctx):
    ir, err = _index_rule_from_params(ctx.params)
    if err:
        ctx.fail("(规则)", err)
        return
    keep_name = bool(ctx.params.get("keep_original", True))

    def build_new(path, name, n):
        stem, ext = os.path.splitext(name)
        base = stem if keep_name else ""
        return ir.build_name(base, n) + ext

    _plan_renames(ctx, [(p, os.path.basename(p))
                        for p in _iter_files(ctx)], build_new)


register(Feature(
    id="create_file_index",
    name="编排文件序号",
    category=CATEGORY,
    desc="对所有文件按数字、时间日期或随机文本进行批量编排序号（前缀或后缀）",
    input_mode=MODE_FILES,
    params=[
        Param("index_type", "序号类型", PARAM_CHOICE, R.INDEX_NUMBER,
              options=[(R.INDEX_NUMBER, "数字序号"), (R.INDEX_DATE, "时间日期"),
                       (R.INDEX_RANDOM, "随机文本")]),
        Param("index_position", "位置", PARAM_CHOICE, "prefix",
              options=[("prefix", "前缀"), ("suffix", "后缀")]),
        Param("start", "起始编号", PARAM_INT, 1),
        Param("step", "步长", PARAM_INT, 1),
        Param("padding", "补零位数", PARAM_INT, 3),
        Param("date_format", "日期格式(strftime)", PARAM_TEXT, "%Y%m%d",
              help="时间日期类型用，如 %Y%m%d 或 %Y-%m-%d"),
        Param("random_length", "随机文本长度", PARAM_INT, 6),
        Param("separator", "连接符", PARAM_TEXT, "_"),
        Param("keep_original", "保留原文件名", PARAM_BOOL, True,
              help="不勾选则仅用序号作为文件名"),
    ],
    run=_run_create_file_index,
))


# ════════ 6. 编排文件夹序号 ════════

def _run_create_folder_index(ctx):
    ir, err = _index_rule_from_params(ctx.params)
    if err:
        ctx.fail("(规则)", err)
        return
    keep_name = bool(ctx.params.get("keep_original", True))

    def build_new(path, name, n):
        base = name if keep_name else ""
        return ir.build_name(base, n)

    _plan_renames(ctx, [(p, os.path.basename(p))
                        for p in _iter_folders(ctx)], build_new)


register(Feature(
    id="create_folder_index",
    name="编排文件夹序号",
    category=CATEGORY,
    desc="对所有文件夹按数字、时间日期或随机文本进行批量编排序号（前缀或后缀）",
    input_mode=MODE_FOLDERS,
    params=[
        Param("index_type", "序号类型", PARAM_CHOICE, R.INDEX_NUMBER,
              options=[(R.INDEX_NUMBER, "数字序号"), (R.INDEX_DATE, "时间日期"),
                       (R.INDEX_RANDOM, "随机文本")]),
        Param("index_position", "位置", PARAM_CHOICE, "prefix",
              options=[("prefix", "前缀"), ("suffix", "后缀")]),
        Param("start", "起始编号", PARAM_INT, 1),
        Param("step", "步长", PARAM_INT, 1),
        Param("padding", "补零位数", PARAM_INT, 3),
        Param("date_format", "日期格式(strftime)", PARAM_TEXT, "%Y%m%d"),
        Param("random_length", "随机文本长度", PARAM_INT, 6),
        Param("separator", "连接符", PARAM_TEXT, "_"),
        Param("keep_original", "保留原文件夹名", PARAM_BOOL, True),
    ],
    run=_run_create_folder_index,
))


# ════════ 7. 按规则修改文件扩展名 ════════

def _run_modify_file_ext(ctx):
    new_ext = str(ctx.params.get("new_ext", "")).strip().lstrip(".")
    ext_mode = ctx.params.get("ext_mode", "exact")
    ext_find = str(ctx.params.get("ext_find", "")).strip().lstrip(".")
    if not new_ext:
        ctx.fail("(参数)", "请填写新扩展名（不带点，如 txt）")
        return
    if ext_mode == "find" and not ext_find:
        ctx.fail("(参数)", "按扩展名筛选模式需要填写「查找扩展名」")
        return
    if any(c in new_ext for c in '\\/:*?"<>|'):
        ctx.fail("(参数)", f"新扩展名含非法字符: {new_ext}")
        return

    def build_new(path, name, n):
        stem, ext = os.path.splitext(name)
        new_e = R.apply_ext_rule(ext, new_ext, ext_mode, ext_find)
        if new_e == ext.lstrip("."):
            return None
        return stem + "." + new_e

    _plan_renames(ctx, [(p, os.path.basename(p))
                        for p in _iter_files(ctx)], build_new)


register(Feature(
    id="modify_file_ext",
    name="按规则修改文件扩展名",
    category=CATEGORY,
    desc="支持对所有文件扩展名的修改。注意：这里只是修改扩展名，「不是」文件格式转换，"
         "通常用于处理文本文件，而不是二进制文件",
    input_mode=MODE_FILES,
    params=[
        Param("new_ext", "新扩展名", PARAM_TEXT, "txt",
              help="不带点；⚠ 仅改名不转换内容，二进制文件请用「格式转换」分类"),
        Param("ext_mode", "作用范围", PARAM_CHOICE, "exact",
              options=[("exact", "所有文件"), ("find", "仅指定扩展名的文件")]),
        Param("ext_find", "查找扩展名", PARAM_TEXT, "",
              help="作用范围=仅指定时填写，如 jpg"),
    ],
    run=_run_modify_file_ext,
))
