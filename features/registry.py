"""功能注册表 —— 统一功能框架的核心。

每个功能 = Feature(id, name, category, desc, input_mode, accepted_exts, params, run)。
UI 按注册表自动生成表单；批量引擎按 run(ctx) 执行。
后续批次（B2~B7）只需新建 features/xxx.py 并 @register 即可接入，无需改 UI。
"""

import os
from dataclasses import dataclass, field

# 输入模式
MODE_FILES = "files"      # 只选文件
MODE_FOLDERS = "folders"  # 只选文件夹
MODE_BOTH = "both"        # 都可
MODE_PARAMS = "params"    # 路径来自参数本身（如 Excel 清单），忽略预览区选择

# 参数控件类型
PARAM_TEXT = "text"
PARAM_TEXTAREA = "textarea"   # 多行文本（B7a 新增，纯加法）
PARAM_INT = "int"
PARAM_BOOL = "bool"
PARAM_CHOICE = "choice"
PARAM_FILE = "file"       # 选择单个文件（如 Excel）
PARAM_FOLDER = "folder"   # 选择文件夹


@dataclass
class Param:
    """一个参数控件定义。"""
    key: str
    label: str
    type: str = PARAM_TEXT          # text|int|bool|choice|file|folder
    default: object = ""
    options: list = field(default_factory=list)  # choice 选项
    help: str = ""                  # 控件旁提示文案


@dataclass
class Feature:
    """一个功能。run(ctx) 用 ctx.paths/ctx.params，逐条 ctx.ok/fail/skip。"""
    id: str
    name: str
    category: str
    desc: str
    input_mode: str = MODE_FILES
    accepted_exts: list = field(default_factory=list)  # 如 [".docx"]，空 = 不限
    params: list = field(default_factory=list)         # [Param]
    run: object = None                                 # callable(ctx)
    status: str = "ready"                              # ready|planned（planned=规划中，UI 禁用执行）

    def validate_params(self, params):
        """轻校验：必填文本非空。返回错误信息或 None。"""
        for p in self.params:
            v = params.get(p.key)
            if p.type == PARAM_TEXT and not str(v or "").strip() and p.default:
                return f"参数「{p.label}」不能为空"
        return None


# ── 注册表 ──

_FEATURES = {}          # id -> Feature
_CATEGORY_ORDER = []    # 分类出现顺序


def register(feature):
    if feature.id in _FEATURES:
        raise ValueError(f"功能 id 重复: {feature.id}")
    _FEATURES[feature.id] = feature
    if feature.category not in _CATEGORY_ORDER:
        _CATEGORY_ORDER.append(feature.category)
    return feature


def all_features():
    return list(_FEATURES.values())


def get_feature(fid):
    return _FEATURES.get(fid)


def categories():
    """分类名列表（按注册顺序）。"""
    return list(_CATEGORY_ORDER)


def features_by_category():
    """{分类: [Feature]} 保持注册顺序。"""
    out = {}
    for cat in _CATEGORY_ORDER:
        out[cat] = [f for f in _FEATURES.values() if f.category == cat]
    return out


# ── 路径收集辅助（features 共用） ──

def collect_files(folders, recursive=False):
    """从文件夹列表收集文件路径。"""
    files = []
    for folder in folders:
        if os.path.isfile(folder):
            files.append(folder)
            continue
        if recursive:
            for root, _dirs, names in os.walk(folder):
                for n in sorted(names):
                    files.append(os.path.join(root, n))
        else:
            try:
                for n in sorted(os.listdir(folder)):
                    p = os.path.join(folder, n)
                    if os.path.isfile(p):
                        files.append(p)
            except OSError:
                pass
    return files


def collect_folders(folders):
    """从文件夹列表收集直接子文件夹路径。"""
    subs = []
    for folder in folders:
        if not os.path.isdir(folder):
            continue
        try:
            for n in sorted(os.listdir(folder)):
                p = os.path.join(folder, n)
                if os.path.isdir(p):
                    subs.append(p)
        except OSError:
            pass
    return subs


def filter_by_ext(paths, exts):
    """按扩展名过滤（exts 空 = 不过滤）。大小写不敏感。"""
    if not exts:
        return list(paths)
    allowed = {e.lower() for e in exts}
    return [p for p in paths if os.path.splitext(p)[1].lower() in allowed]


def unique_rename(path, desired_name):
    """目标名已存在且不是自己时，加 (1) (2) 后缀避免覆盖。"""
    folder = os.path.dirname(path)
    candidate = os.path.join(folder, desired_name)
    if candidate == path:
        return candidate
    stem, ext = os.path.splitext(desired_name)
    n = 1
    while os.path.exists(candidate):
        candidate = os.path.join(folder, f"{stem}({n}){ext}")
        n += 1
    return candidate
