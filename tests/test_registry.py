"""features.registry —— 注册表 API + 路径收集/过滤/防重名辅助。"""

import os

import pytest

from features import registry as F


def test_register_and_lookup():
    f = F.Feature(id="t_feat", name="测试功能", category="测试分类", desc="t", run=lambda ctx: None)
    F.register(f)
    assert F.get_feature("t_feat") is f
    assert any(x.id == "t_feat" for x in F.all_features())
    assert "测试分类" in F.categories()
    by_cat = F.features_by_category()
    assert f in by_cat["测试分类"]


def test_duplicate_id_rejected():
    F.register(F.Feature(id="dup_x", name="d", category="c", desc="d", run=None))
    with pytest.raises(ValueError):
        F.register(F.Feature(id="dup_x", name="d", category="c", desc="d", run=None))


def test_collect_files_direct_and_recursive(tmp_path):
    a = tmp_path / "a.txt"; a.write_text("a")
    sub = tmp_path / "sub"; sub.mkdir()
    (sub / "b.txt").write_text("b")
    direct = F.collect_files([str(tmp_path)], recursive=False)
    assert [os.path.basename(p) for p in direct] == ["a.txt"]
    deep = F.collect_files([str(tmp_path)], recursive=True)
    assert {os.path.basename(p) for p in deep} == {"a.txt", "b.txt"}


def test_collect_files_passthrough_file(tmp_path):
    a = tmp_path / "a.txt"; a.write_text("a")
    assert F.collect_files([str(a)]) == [str(a)]


def test_collect_folders(tmp_path):
    for name in ("x", "y", "file.txt"):
        p = tmp_path / name
        (p.mkdir() if name != "file.txt" else p.write_text("f"))
    subs = F.collect_folders([str(tmp_path)])
    assert [os.path.basename(p) for p in subs] == ["x", "y"]


def test_filter_by_ext_case_insensitive(tmp_path):
    files = [str(tmp_path / n) for n in ("a.TXT", "b.txt", "c.docx")]
    got = F.filter_by_ext(files, [".txt"])
    assert [os.path.basename(p) for p in got] == ["a.TXT", "b.txt"]
    assert F.filter_by_ext(files, []) == files  # 空 = 不过滤


def test_unique_rename(tmp_path):
    base = tmp_path / "a.txt"
    base.write_text("1")
    # 名字没变 -> 原样
    assert F.unique_rename(str(base), "a.txt") == str(base)
    # 目标已存在 -> 加 (1)
    other = tmp_path / "b.txt"
    other.write_text("2")
    assert F.unique_rename(str(base), "b.txt") == str(tmp_path / "b(1).txt")
