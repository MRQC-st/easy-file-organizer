"""core.rules —— 查找替换 / 编排序号 / 大小写 / 扩展名 / 规则集 JSON。"""

import json
import os
import re
import string

import pytest

from core import rules as R


# ── 查找替换 ──

class TestReplaceRule:
    def test_exact_replaces_all(self):
        r = R.ReplaceRule(find="abc", replace="xy")
        assert r.apply("abcabc") == "xyxy"
        assert r.validate() is None

    def test_exact_empty_find_is_identity(self):
        r = R.ReplaceRule(find="", replace="x")
        assert r.apply("abc") == "abc"

    def test_fuzzy_case_insensitive(self):
        r = R.ReplaceRule(find="abc", replace="z", mode=R.MODE_FUZZY)
        assert r.apply("XabcABCyAbC") == "Xzzyz"

    def test_fuzzy_escaped_replacement(self):
        r = R.ReplaceRule(find="a", replace=r"\1b", mode=R.MODE_FUZZY)
        # 普通文本替换不应把 \1 当反向引用
        assert "b" in r.apply("a")

    def test_regex_replace(self):
        r = R.ReplaceRule(find=r"file(\d+)", replace="doc$1",
                          mode=R.MODE_REGEX, use_regex_in_replace=True)
        assert r.apply("file12x") == "doc12x"

    def test_regex_literal_replacement_escapes(self):
        r = R.ReplaceRule(find=r"\d+", replace="N", mode=R.MODE_REGEX)
        assert r.apply("a12b3") == "aNbN"

    def test_invalid_regex_reports_error(self):
        r = R.ReplaceRule(find="a(", mode=R.MODE_REGEX)
        assert r.validate() and "正则" in r.validate()

    def test_unknown_mode_reports_error(self):
        r = R.ReplaceRule(find="a", mode="nope")
        assert r.validate()

    def test_apply_rules_sequence(self):
        rules = [R.ReplaceRule(find="a", replace="b"),
                 R.ReplaceRule(find="b", replace="c")]
        assert R.apply_rules("a", rules) == "c"


# ── 编排序号 ──

class TestIndexRule:
    def test_number_padding(self):
        ir = R.IndexRule(start=1, padding=3)
        assert ir.build_name("photo", 0) == "001_photo"
        assert ir.build_name("photo", 2) == "003_photo"

    def test_number_step_suffix(self):
        ir = R.IndexRule(start=10, step=5, position="suffix", separator="-")
        assert ir.build_name("f", 0) == "f-010"
        assert ir.build_name("f", 1) == "f-015"  # 补零 3 位生效

    def test_date_format(self):
        ir = R.IndexRule(index_type=R.INDEX_DATE, date_format="%Y%m%d")
        frag = ir.generate(0)
        assert re.fullmatch(r"\d{8}", frag)

    def test_random_length_and_charset(self):
        chars = string.digits
        ir = R.IndexRule(index_type=R.INDEX_RANDOM,
                         random_length=8, random_chars=chars)
        frag = ir.generate(0)
        assert len(frag) == 8 and set(frag) <= set(chars)

    def test_empty_stem(self):
        ir = R.IndexRule()
        assert ir.build_name("", 0) == "001"

    def test_invalid_inputs(self):
        assert R.IndexRule(index_type="nope").validate()
        assert R.IndexRule(start=1, step=0).validate()
        assert R.IndexRule(position="middle").validate()
        assert R.IndexRule().validate() is None


# ── 大小写 / 扩展名 ──

class TestCaseAndExt:
    def test_case(self):
        assert R.apply_case("abc", R.CASE_UPPER) == "ABC"
        assert R.apply_case("ABC", R.CASE_LOWER) == "abc"
        assert R.apply_case("abc", R.CASE_TITLE) == "Abc"
        assert R.apply_case("abc", R.CASE_NONE) == "abc"

    def test_ext_exact(self):
        assert R.apply_ext_rule(".jpg", "png") == "png"

    def test_ext_find_only_matching(self):
        assert R.apply_ext_rule(".JPG", "webp", "find", "jpg") == "webp"
        assert R.apply_ext_rule(".png", "webp", "find", "jpg") == "png"


# ── 对应关系 ──

def test_mapping_pair():
    m = R.MappingPair(old="a", new="b")
    assert m.apply("a") == "b"
    assert m.apply("c") == "c"


# ── 规则集 JSON 往返 ──

def test_ruleset_json_roundtrip(tmp_path):
    rs = R.RuleSet(
        replace_rules=[R.ReplaceRule("a", "b", mode=R.MODE_REGEX),
                       R.ReplaceRule("x", "y", mode=R.MODE_FUZZY)],
        index_rule=R.IndexRule(start=5, padding=4),
        case_mode=R.CASE_UPPER,
        mappings=[R.MappingPair("p", "q")],
    )
    path = str(tmp_path / "rules.json")
    R.save_rules(rs, path)
    raw = json.loads(open(path, encoding="utf-8").read())
    assert raw["case_mode"] == R.CASE_UPPER
    rs2 = R.load_rules(path)
    assert len(rs2.replace_rules) == 2
    assert rs2.replace_rules[0].mode == R.MODE_REGEX
    assert rs2.index_rule.start == 5
    assert rs2.mappings[0].old == "p"
    assert rs2.validate() is None


def test_ruleset_empty_load(tmp_path):
    path = str(tmp_path / "empty.json")
    with open(path, "w", encoding="utf-8") as f:
        json.dump({}, f)
    rs = R.load_rules(path)
    assert rs.replace_rules == [] and rs.index_rule is None
    assert rs.validate() is None
