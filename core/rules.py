"""规则引擎 —— 查找替换（精确/模糊/正则）+ 编排序号 + 大小写/扩展名规则。

规则可导入导出 JSON（save_rules / load_rules），供 UI 的规则管理与后续批次复用。
纯函数无 IO 依赖（除 JSON 读写），全部可确定性测试。
"""

import json
import random
import re
import string
from dataclasses import dataclass, field, asdict
from datetime import datetime


# ── 查找替换规则 ──

MODE_EXACT = "exact"    # 精确：全部出现处替换
MODE_FUZZY = "fuzzy"    # 模糊：不区分大小写（wodeabc「模糊查找」语义）
MODE_REGEX = "regex"    # 正则：re.sub


@dataclass
class ReplaceRule:
    """一条查找替换规则。"""
    find: str = ""
    replace: str = ""
    mode: str = MODE_EXACT  # exact | fuzzy | regex
    use_regex_in_replace: bool = False  # regex 模式下替换串中 $1/$2 反向引用

    def validate(self):
        if self.mode == MODE_REGEX:
            try:
                re.compile(self.find)
            except re.error as e:
                return f"正则表达式无效: {e}"
        if self.mode not in (MODE_EXACT, MODE_FUZZY, MODE_REGEX):
            return f"未知模式: {self.mode}"
        return None

    def apply(self, text):
        """对一段文本应用本规则，返回新文本。"""
        if not self.find:
            return text
        if self.mode == MODE_EXACT:
            return text.replace(self.find, self.replace)
        if self.mode == MODE_FUZZY:
            pattern = re.compile(re.escape(self.find), re.IGNORECASE)
            return pattern.sub(self.replace.replace("\\", "\\\\"), text)
        # regex
        replacement = self.replace
        if self.use_regex_in_replace:
            replacement = re.sub(r"\$(\d+)", r"\\\1", replacement)
        else:
            replacement = replacement.replace("\\", "\\\\")
        return re.compile(self.find).sub(replacement, text)


def apply_rules(text, rules):
    """按顺序应用一组规则。"""
    for r in rules:
        text = r.apply(text)
    return text


# ── 序号编排规则 ──

INDEX_NUMBER = "number"   # 数字序号
INDEX_DATE = "date"       # 时间日期
INDEX_RANDOM = "random"   # 随机文本


@dataclass
class IndexRule:
    """编排序号规则：生成 prefix/suffix 片段。"""
    index_type: str = INDEX_NUMBER   # number | date | random
    position: str = "prefix"         # prefix | suffix
    start: int = 1
    step: int = 1
    padding: int = 3                 # 数字补零位数
    date_format: str = "%Y%m%d"      # datetime strftime 格式
    random_length: int = 6
    random_chars: str = string.ascii_lowercase + string.digits
    separator: str = "_"             # 与原文件名之间的连接符

    def validate(self):
        if self.index_type not in (INDEX_NUMBER, INDEX_DATE, INDEX_RANDOM):
            return f"未知序号类型: {self.index_type}"
        if self.position not in ("prefix", "suffix"):
            return f"未知位置: {self.position}"
        if self.index_type == INDEX_NUMBER and self.step <= 0:
            return "步长必须为正整数"
        return None

    def generate(self, n):
        """生成第 n 个（0-based）序号片段。"""
        if self.index_type == INDEX_NUMBER:
            value = self.start + n * self.step
            return str(value).zfill(max(1, self.padding))
        if self.index_type == INDEX_DATE:
            return datetime.now().strftime(self.date_format)
        # random
        return "".join(random.SystemRandom().choice(self.random_chars)
                       for _ in range(max(1, self.random_length)))

    def build_name(self, stem, n):
        """stem：不含扩展名的名称主体。返回 拼接序号后的主体。"""
        frag = self.generate(n)
        if self.position == "prefix":
            return frag + self.separator + stem if stem else frag
        return stem + self.separator + frag if stem else frag


# ── 大小写 / 扩展名规则 ──

CASE_NONE = "none"
CASE_UPPER = "upper"
CASE_LOWER = "lower"
CASE_TITLE = "capitalize"


def apply_case(stem, case):
    if case == CASE_UPPER:
        return stem.upper()
    if case == CASE_LOWER:
        return stem.lower()
    if case == CASE_TITLE:
        return stem.capitalize()
    return stem


def apply_ext_rule(ext, new_ext, ext_mode="exact", ext_find=""):
    """扩展名规则。ext_mode: exact(全部改成 new_ext) | find(仅 ext_find 匹配的改)。

    ext/new_ext 均不带点；返回新扩展名（不带点）。
    """
    ext = ext.lstrip(".")
    new_ext = new_ext.lstrip(".")
    if ext_mode == "find":
        return new_ext if ext.lower() == ext_find.lstrip(".").lower() else ext
    return new_ext


# ── 对应关系列表（Excel 导入替换的内存版） ──

@dataclass
class MappingPair:
    """一条「原值 → 新值」对应关系。"""
    old: str = ""
    new: str = ""

    def apply(self, name):
        return self.new if name == self.old else name


# ── 规则集 JSON 导入导出 ──

@dataclass
class RuleSet:
    """一个功能可保存的完整规则集。"""
    replace_rules: list = field(default_factory=list)   # [ReplaceRule]
    index_rule: IndexRule = None
    case_mode: str = CASE_NONE
    mappings: list = field(default_factory=list)        # [MappingPair]

    def to_dict(self):
        return {
            "replace_rules": [asdict(r) for r in self.replace_rules],
            "index_rule": asdict(self.index_rule) if self.index_rule else None,
            "case_mode": self.case_mode,
            "mappings": [asdict(m) for m in self.mappings],
        }

    @classmethod
    def from_dict(cls, d):
        rs = cls()
        rs.replace_rules = [ReplaceRule(**r) for r in d.get("replace_rules", [])]
        ir = d.get("index_rule")
        rs.index_rule = IndexRule(**ir) if ir else None
        rs.case_mode = d.get("case_mode", CASE_NONE)
        rs.mappings = [MappingPair(**m) for m in d.get("mappings", [])]
        return rs

    def validate(self):
        """返回第一条错误信息，全部有效返回 None。"""
        for r in self.replace_rules:
            err = r.validate()
            if err:
                return err
        if self.index_rule:
            err = self.index_rule.validate()
            if err:
                return err
        return None


def save_rules(rule_set, path):
    with open(path, "w", encoding="utf-8") as f:
        json.dump(rule_set.to_dict(), f, ensure_ascii=False, indent=2)


def load_rules(path):
    with open(path, "r", encoding="utf-8") as f:
        return RuleSet.from_dict(json.load(f))
