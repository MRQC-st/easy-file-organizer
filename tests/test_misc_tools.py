"""B7a「其它」族测试 —— 15 个功能，经 run_task 走 B1 框架。

测试纪律：CI 不碰真实网络/剪贴板/回收站 —— my_ip 的外网查询 patch
urllib.request.urlopen；剪贴板 patch pyperclip.paste/copy；删除类的
send2trash 走 features.misc_tools._to_trash 替换为临时目录移动。
"""
import json
import os
import re
import shutil
import urllib.request

import pytest

import features.misc_tools as MT
from features.registry import get_feature


def _run(fid, *paths, **params):
    from core.task_engine import run_task
    ctx, s = run_task(get_feature(fid), list(paths), dict(params or {}))
    return ctx, s


def _mk(path, content="x"):
    path = str(path)
    os.makedirs(os.path.dirname(path) or ".", exist_ok=True)
    with open(path, "w", encoding="utf-8") as f:
        f.write(content)
    return path


def _mkxlsx(path, rows):
    from openpyxl import Workbook
    wb = Workbook()
    ws = wb.active
    for row in rows:
        ws.append(list(row))
    wb.save(str(path))
    return str(path)


def _detail(ctx):
    return "\n".join(r.detail for r in ctx.results)


# ════════ 1. 按扩展名分类 ════════

def test_classify_by_ext_copy(tmp_path):
    src = tmp_path / "src"
    src.mkdir()
    _mk(src / "a.txt")
    _mk(src / "b.txt")
    _mk(src / "c.md")
    _mk(src / "README")          # 无扩展名
    out = tmp_path / "out"
    ctx, s = _run("classify_by_ext", str(src), out_dir=str(out))
    assert s["fail"] == 0 and s["ok"] == 4
    assert {p for p in os.listdir(out / "txt")} == {"a.txt", "b.txt"}
    assert os.listdir(out / "md") == ["c.md"]
    assert os.listdir(out / "无扩展名") == ["README"]
    assert os.path.exists(src / "a.txt")  # copy 原件保留


def test_classify_by_ext_recursive_and_move_undo(tmp_path):
    src = tmp_path / "src"
    _mk(src / "sub" / "deep.txt")
    out = tmp_path / "out"
    ctx, s = _run("classify_by_ext", str(src), out_dir=str(out),
                  recursive=True, mode="move")
    assert s["ok"] == 1
    moved = out / "txt" / "deep.txt"
    assert moved.exists() and not (src / "sub" / "deep.txt").exists()
    # 撤销 = 还原文件位置
    ctx.undo_op.undo()
    assert (src / "sub" / "deep.txt").exists() and not moved.exists()


def test_classify_by_ext_requires_out_dir(tmp_path):
    src = tmp_path / "s"
    src.mkdir()
    ctx, s = _run("classify_by_ext", str(src))
    assert s["fail"] == 1 and "输出目录" in ctx.results[0].detail


# ════════ 2/3. 归集复制 ════════

def test_gather_files_with_name_conflict(tmp_path):
    a = _mk(tmp_path / "d1" / "same.txt", "A")
    b = _mk(tmp_path / "d2" / "same.txt", "B")
    c = _mk(tmp_path / "d3" / "other.txt")
    out = tmp_path / "out"
    ctx, s = _run("gather_files_to_one", a, b, c, out_dir=str(out))
    assert s["fail"] == 0 and s["ok"] == 3
    names = sorted(os.listdir(out))
    assert names == ["other.txt", "same(1).txt", "same.txt"]
    assert (out / "same.txt").read_text(encoding="utf-8") == "A"
    assert (out / "same(1).txt").read_text(encoding="utf-8") == "B"


def test_gather_folders_conflict(tmp_path):
    f1 = tmp_path / "f1"; (f1 / "x").mkdir(parents=True)
    _mk(f1 / "x" / "1.txt")
    f2 = tmp_path / "f2"; (f2 / "x").mkdir(parents=True)
    _mk(f2 / "x" / "2.txt")
    out = tmp_path / "out"
    ctx, s = _run("gather_folders_to_one", str(f1 / "x"), str(f2 / "x"),
                  out_dir=str(out))
    assert s["ok"] == 2 and s["fail"] == 0
    assert {n for n in os.listdir(out)} == {"x", "x(1)"}


def test_gather_requires_out_dir(tmp_path):
    a = _mk(tmp_path / "a.txt")
    ctx, s = _run("gather_files_to_one", a)
    assert s["fail"] == 1


# ════════ 4. 复制到多个位置 ════════

def test_copy_to_many(tmp_path):
    a = _mk(tmp_path / "a.txt")
    folder = tmp_path / "fold"; _mk(folder / "in.txt")
    t1 = tmp_path / "t1"; t1.mkdir()
    t2 = tmp_path / "t2"; t2.mkdir()
    missing = tmp_path / "nope"
    targets = "%s\n%s\n%s" % (t1, t2, missing)
    ctx, s = _run("copy_to_many", a, str(folder), out_dirs=targets)
    assert s["ok"] == 4 and s["skip"] == 2  # missing 目标 ×2 跳过
    assert (t1 / "a.txt").exists() and (t2 / "a.txt").exists()
    assert (t1 / "fold" / "in.txt").exists()


def test_copy_to_many_requires_targets(tmp_path):
    a = _mk(tmp_path / "a.txt")
    ctx, s = _run("copy_to_many", a, out_dirs="")
    assert s["fail"] == 1


# ════════ 5. 导入 Excel 复制 ════════

def test_copy_from_excel(tmp_path):
    src_file = _mk(tmp_path / "s" / "a.txt")
    src_dir = tmp_path / "s" / "d"; _mk(src_dir / "in.txt")
    out = tmp_path / "out"
    excel = _mkxlsx(tmp_path / "plan.xlsx", [
        ["源路径", "目标路径"],                       # 表头 → 自动跳过
        [src_file, str(out / "a.txt")],
        [str(src_dir), str(out / "nested" / "d")],
        [str(tmp_path / "ghost.txt"), str(out / "g.txt")],  # 不存在 → skip
    ])
    ctx, s = _run("copy_from_excel", excel_path=excel)
    assert s["ok"] == 2 and s["skip"] == 1
    assert (out / "a.txt").exists()
    assert (out / "nested" / "d" / "in.txt").exists()  # 父目录自动创建


def test_copy_from_excel_no_header(tmp_path):
    src = _mk(tmp_path / "a.txt")
    out = tmp_path / "o"
    excel = _mkxlsx(tmp_path / "p.xlsx", [[src, str(out / "a.txt")]])
    ctx, s = _run("copy_from_excel", excel_path=excel)
    assert s["ok"] == 1 and (out / "a.txt").exists()


def test_copy_from_excel_bad_input(tmp_path):
    excel = _mkxlsx(tmp_path / "p.xlsx", [["only-a-col", ""]])
    ctx, s = _run("copy_from_excel", excel_path=excel)
    assert s["fail"] == 1 and "没有有效" in ctx.results[0].detail


# ════════ 6. 同名文件夹 ════════

def test_create_same_name_folder(tmp_path):
    f = _mk(tmp_path / "test" / "a.txt", "body")
    ctx, s = _run("create_same_name_folder", f)
    assert s["ok"] == 1
    assert (tmp_path / "test" / "a" / "a.txt").read_text(encoding="utf-8") == "body"
    assert not (tmp_path / "test" / "a.txt").exists()
    ctx.undo_op.undo()  # 撤销 = 还原文件位置
    assert (tmp_path / "test" / "a.txt").exists()


def test_create_same_name_folder_conflict(tmp_path):
    f = _mk(tmp_path / "a.txt")
    (tmp_path / "a").mkdir()  # 同名文件夹已存在 → 自动 a(1)
    ctx, s = _run("create_same_name_folder", f)
    assert s["ok"] == 1
    assert (tmp_path / "a(1)" / "a.txt").exists()


def test_create_same_name_folder_skips_dirs(tmp_path):
    d = tmp_path / "d"; d.mkdir()
    ctx, s = _run("create_same_name_folder", str(d))
    assert s["skip"] == 1


# ════════ 7. 导入 Excel 创建路径 ════════

def test_create_from_excel_auto(tmp_path):
    base = tmp_path / "c"
    excel = _mkxlsx(tmp_path / "p.xlsx", [
        ["路径"],                                     # 表头跳过
        [str(base / "project" / "notes.txt")],        # 含扩展名 → 文件
        [str(base / "logs" / "app")],                 # 无扩展名 → 文件夹
        [str(base / "project" / "notes.txt")],        # 已存在 → skip
    ])
    ctx, s = _run("create_from_excel", excel_path=excel)
    assert s["ok"] == 2 and s["skip"] == 1
    assert (base / "project" / "notes.txt").read_text(encoding="utf-8") == ""
    assert (base / "logs" / "app").is_dir()
    ctx.undo_op.undo()  # 撤销 = 删除新建项
    assert not (base / "project").exists()


def test_create_from_excel_force_folder(tmp_path):
    base = tmp_path / "c"
    excel = _mkxlsx(tmp_path / "p.xlsx", [[str(base / "x" / "y.z")]])
    ctx, s = _run("create_from_excel", excel_path=excel, path_type="folder")
    assert s["ok"] == 1 and (base / "x" / "y.z").is_dir()


# ════════ 8/9. 删除 ════════

@pytest.fixture()
def fake_trash(tmp_path, monkeypatch):
    """回收站替换：_to_trash 改为移入临时目录，绝不碰真回收站。"""
    trash = tmp_path / "__trash__"
    trash.mkdir()
    def _fake(path):
        shutil.move(path, trash / os.path.basename(path))
    monkeypatch.setattr(MT, "_to_trash", _fake)
    return trash


def test_delete_files_trash(tmp_path, fake_trash):
    a = _mk(tmp_path / "a.txt")
    ctx, s = _run("delete_files", a)
    assert s["ok"] == 1 and "回收站" in ctx.results[0].detail
    assert not os.path.exists(a) and (fake_trash / "a.txt").exists()


def test_delete_files_preview(tmp_path):
    a = _mk(tmp_path / "a.txt")
    ctx, s = _run("delete_files", a, preview_only=True)
    assert s["ok"] == 1 and "未执行" in ctx.results[0].detail
    assert os.path.exists(a)


def test_delete_files_permanent(tmp_path, fake_trash):
    a = _mk(tmp_path / "a.txt")
    ctx, s = _run("delete_files", a, permanent=True)
    assert s["ok"] == 1
    assert not os.path.exists(a) and list(fake_trash.iterdir()) == []


def test_delete_files_type_guard(tmp_path):
    d = tmp_path / "d"; d.mkdir()
    ctx, s = _run("delete_files", str(d))
    assert s["skip"] == 1


def test_delete_folders_trash_and_permanent(tmp_path, fake_trash):
    d = tmp_path / "d1"; _mk(d / "sub" / "x.txt")
    ctx, s = _run("delete_folders", str(d))
    assert s["ok"] == 1 and (fake_trash / "d1" / "sub" / "x.txt").exists()
    d2 = tmp_path / "d2"; _mk(d2 / "y.txt")
    ctx, s = _run("delete_folders", str(d2), permanent=True)
    assert s["ok"] == 1 and not d2.exists()


# ════════ 10. 正则测试 ════════

def test_regex_test_matches_groups(tmp_path):
    ctx, s = _run("regex_test",
                  pattern=r"(?P<y>\d{4})-(\d{2})",
                  test_text="2024-01 2024-02 x 1999-12",
                  flags="",
                  replace_with="Y")
    assert s["ok"] == 1
    d = ctx.results[0].detail
    assert d.count("2024-01") >= 1 and "G2=01" in d and "y=2024" in d
    assert "Y" in d and "无匹配" not in d


def test_regex_test_flags_and_no_match(tmp_path):
    ctx, s = _run("regex_test", pattern="ABC", test_text="abc", flags="i")
    assert s["ok"] == 1 and "ABC" in _detail(ctx)
    ctx, s = _run("regex_test", pattern="zzz", test_text="abc")
    assert s["ok"] == 1 and "无匹配" in ctx.results[0].detail


def test_regex_test_bad_pattern_fails_cleanly(tmp_path):
    ctx, s = _run("regex_test", pattern="([unclosed", test_text="x")
    assert s["fail"] == 1 and "无效" in ctx.results[0].detail


def test_regex_test_bad_flags(tmp_path):
    ctx, s = _run("regex_test", pattern="a", test_text="a", flags="q")
    assert s["fail"] == 1


# ════════ 11. 正则生成器 ════════

def test_build_regex_blocks():
    p, err = MT.build_regex({
        "anchor_start": "^", "literal": "ID-", "char_class": r"\d",
        "quantifier": "{n,m}", "quant_n": 3, "quant_m": 5,
        "group": "(?P<n>)", "group_name": "num", "alternation": "N/A",
        "anchor_end": "$",
    })
    assert err is None
    # 拼接顺序：字面量+字符类 → 量词 → 分组 → 或分支 → 锚点
    assert p == r"^(?:(?P<num>ID-\d{3,5})|N/A)$"
    m = re.match(p, "ID-12345")
    assert m and m.group("num") == "ID-12345"


def test_build_regex_alternation_without_anchors():
    p, err = MT.build_regex({"literal": "cat", "alternation": "dog"})
    assert err is None and p == "(?:cat|dog)"
    assert re.match(p, "cat") and re.match(p, "dog") and not re.match(p, "cow")


def test_build_regex_requires_content():
    p, err = MT.build_regex({"literal": "", "char_class": ""})
    assert p is None and err


def test_regex_builder_run(tmp_path):
    ctx, s = _run("regex_builder", literal="a", char_class=r"\d",
                  quantifier="+", test_text="a1 a22 b")
    assert s["ok"] == 1
    d = ctx.results[0].detail
    assert "a\\d+" in d and "a1" in d and "a2" in d


def test_regex_builder_custom_class_and_quant_n(tmp_path):
    ctx, s = _run("regex_builder", char_class="__custom__",
                  custom_class="[0-9]", quantifier="{n}", quant_n=2,
                  test_text="12 34 x")
    assert s["ok"] == 1 and "[0-9]{2}" in ctx.results[0].detail


def test_regex_builder_invalid_result_fails_cleanly(tmp_path):
    # 自定义字符类自带量词再拼量词 → 无效正则，明确报错不崩
    ctx, s = _run("regex_builder", char_class="__custom__",
                  custom_class="[0-9]{2}", quantifier="{n}", quant_n=2,
                  test_text="12 34 x")
    assert s["fail"] == 1 and "无效" in ctx.results[0].detail


def test_regex_builder_empty_fails(tmp_path):
    ctx, s = _run("regex_builder")
    assert s["fail"] == 1


# ════════ 12. 我的 IP ════════

def _patch_urlopen(monkeypatch, body=None, error=None):
    class _Resp:
        def __enter__(self): return self
        def __exit__(self, *a): return False
        def read(self): return body.encode()
    def fake(url, timeout=None):
        if error is not None:
            raise error
        return _Resp()
    monkeypatch.setattr(urllib.request, "urlopen", fake)


def test_my_ip_online(monkeypatch):
    _patch_urlopen(monkeypatch, body="203.0.113.7")
    ctx, s = _run("my_ip")
    assert s["ok"] == 1
    d = ctx.results[0].detail
    assert "内网 IP" in d and "203.0.113.7" in d and "ipify" in d


def test_my_ip_fallback_second_api(monkeypatch):
    # 第一个 API 抛错 → 回退到 ip.sb
    calls = []
    class _Resp:
        def __enter__(self): return self
        def __exit__(self, *a): return False
        def read(self): return b"198.51.100.9"
    def fake(url, timeout=None):
        url = getattr(url, "full_url", url)  # 兼容 Request 对象
        calls.append(url)
        if "ipify" in url:
            raise OSError("boom")
        return _Resp()
    monkeypatch.setattr(urllib.request, "urlopen", fake)
    ctx, s = _run("my_ip")
    assert s["ok"] == 1 and "198.51.100.9" in ctx.results[0].detail
    assert len(calls) == 2


def test_my_ip_offline(monkeypatch):
    _patch_urlopen(monkeypatch, error=OSError("network unreachable"))
    ctx, s = _run("my_ip")
    assert s["ok"] == 1
    d = ctx.results[0].detail
    assert "查询失败" in d and "内网 IP" in d


# ════════ 13. 剪贴板处理 ════════

@pytest.fixture()
def clipboard_mock(monkeypatch):
    import pyperclip
    state = {"paste": "  Hello   World  \n", "copied": None}
    monkeypatch.setattr(pyperclip, "paste", lambda: state["paste"])
    monkeypatch.setattr(pyperclip, "copy", lambda t: state.__setitem__("copied", t))
    return state


def test_clipboard_trim_and_collapse(clipboard_mock):
    ctx, s = _run("clipboard_process", trim=True, collapse_ws=True)
    assert s["ok"] == 1
    assert clipboard_mock["copied"] == "Hello World"


def test_clipboard_regex_and_case(clipboard_mock):
    clipboard_mock["paste"] = "banana apple banana"
    ctx, s = _run("clipboard_process", regex=r"apple", replacement="fruit",
                  case=MT.CASE_UPPER)
    assert s["ok"] == 1
    assert clipboard_mock["copied"] == "BANANA FRUIT BANANA"


def test_clipboard_bad_regex(clipboard_mock):
    ctx, s = _run("clipboard_process", regex="([bad")
    assert s["fail"] == 1 and "无效" in ctx.results[0].detail


def test_process_clipboard_chain_pure():
    out, err = MT._process_clipboard_text("  a  b ", True, True, r"a", "X",
                                          MT.CASE_TITLE)
    assert err is None and out == "X B"


# ════════ 14. JSON 编辑器 ════════

def test_json_format_minify_sort(tmp_path):
    raw = '{"b":1,"a":{"d":2,"c":[1,2]}}'
    ctx, s = _run("json_editor", json_text=raw, action="format", indent=2)
    assert s["ok"] == 1
    assert json.loads(ctx.results[0].detail) == json.loads(raw)
    ctx, s = _run("json_editor", json_text=raw, action="minify")
    assert ctx.results[0].detail == raw  # 原本即紧凑
    ctx, s = _run("json_editor", json_text=raw, action="sort", indent=2)
    d = ctx.results[0].detail
    assert d.index('"a"') < d.index('"b"')  # 键已排序
    assert json.loads(d) == json.loads(raw)
    ctx, s = _run("json_editor", json_text=raw, action="check")
    assert "有效" in ctx.results[0].detail


def test_json_error_line_col(tmp_path):
    ctx, s = _run("json_editor", json_text='{\n  "a": 1,\n  bad\n}', action="check")
    assert s["fail"] == 1
    d = ctx.results[0].detail
    assert "第 3 行" in d and "列" in d


# ════════ 15. 文本差异对比 ════════

def test_text_diff_stats_and_content(tmp_path):
    a = "alpha\nbeta\ngamma\ndelta"
    b = "alpha\nBETA\ngamma\ndelta\nepsilon"
    ctx, s = _run("text_diff", text_a=a, text_b=b)
    assert s["ok"] == 1
    d = ctx.results[0].detail
    assert "相同 3 行" in d and "新增 2 行" in d and "删除 1 行" in d
    assert "-beta" in d and "+BETA" in d and "+epsilon" in d


def test_text_diff_identical(tmp_path):
    ctx, s = _run("text_diff", text_a="x\ny", text_b="x\ny")
    assert s["ok"] == 1 and "完全相同" in ctx.results[0].detail


# ════════ 注册表完整性 ════════

def test_b7a_registry_complete():
    import features
    reg = features.load_all()
    ids = {f.id for f in reg.all_features() if f.category == "其它"}
    assert ids == {
        "classify_by_ext", "gather_files_to_one", "gather_folders_to_one",
        "copy_to_many", "copy_from_excel", "create_same_name_folder",
        "create_from_excel", "delete_files", "delete_folders",
        "regex_test", "regex_builder", "my_ip", "clipboard_process",
        "json_editor", "text_diff",
    }
    for f in reg.all_features():
        if f.category == "其它":
            assert callable(f.run) and f.desc
