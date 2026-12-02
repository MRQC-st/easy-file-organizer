"""B1「文件名称」7 功能 —— 真实临时文件集成测试。

每个功能跑一遍：注册表取 feature -> run_task(真实 tmp 路径) -> 断言磁盘结果与三态汇总。
"""

import os

import pytest

import features  # noqa: F401  触发注册
from core import task_engine as TE
from features import registry as F


def _feat(fid):
    f = F.get_feature(fid)
    assert f, f"未注册功能: {fid}"
    return f


def _files(d, names):
    out = []
    for n in names:
        p = d / n
        p.write_text(n)
        out.append(str(p))
    return out


def _run(fid, paths, params):
    ctx, s = TE.run_task(_feat(fid), paths, params)
    return ctx, s


# ══ 1. 按规则修改文件名称 ══

def test_modify_file_name(tmp_path):
    names = ["photo_a.txt", "photo_b.txt", "keep.txt"]
    _files(tmp_path, names)
    ctx, s = _run("modify_file_name", [str(tmp_path / n) for n in names],
                  {"find": "photo", "replace": "img", "mode": "exact"})
    assert s["ok"] == 2 and s["skip"] == 1 and s["fail"] == 0
    assert (tmp_path / "img_a.txt").exists() and (tmp_path / "img_b.txt").exists()
    assert (tmp_path / "keep.txt").exists() and not (tmp_path / "photo_a.txt").exists()


def test_modify_file_name_regex_and_case(tmp_path):
    names = ["IMG_01.jpg", "IMG_02.jpg"]
    _files(tmp_path, names)
    ctx, s = _run("modify_file_name", [str(tmp_path / n) for n in names],
                  {"find": r"IMG_(\d+)", "replace": "pic$1", "mode": "regex",
                   "regex_ref": True, "case": "lower", "apply_ext": False})
    assert s["ok"] == 2, [r.detail for r in ctx.results]
    assert (tmp_path / "pic01.jpg").exists() and (tmp_path / "pic02.jpg").exists()


# ══ 2. 导入 Excel 替换文件名称 ══

def test_modify_file_name_from_excel(tmp_path):
    import openpyxl
    names = ["old_a.txt", "old_b.txt"]
    paths = _files(tmp_path, names)
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(["路径", "新名称"])
    ws.append([paths[0], "new_a.txt"])
    ws.append([paths[1], "new_b.txt"])
    ws.append([str(tmp_path / "ghost.txt"), "ghost_new.txt"])  # 不存在 -> 跳过
    xlsx = str(tmp_path / "map.xlsx")
    wb.save(xlsx)

    ctx, s = _run("modify_file_name_from_excel", [], {"excel_path": xlsx})
    assert s["ok"] == 2 and s["skip"] == 1, [(r.status, r.path, r.detail) for r in ctx.results]
    assert (tmp_path / "new_a.txt").exists() and (tmp_path / "new_b.txt").exists()


def test_modify_file_name_from_excel_missing_file(tmp_path):
    ctx, s = _run("modify_file_name_from_excel", [], {"excel_path": ""})
    assert s["fail"] == 1 and "Excel" in ctx.results[0].detail


# ══ 3. 按规则修改文件夹名称 ══

def test_modify_folder_name(tmp_path):
    for n in ("dir_x", "dir_y"):
        (tmp_path / n).mkdir()
    (tmp_path / "plain.txt").write_text("p")
    ctx, s = _run("modify_folder_name", [str(tmp_path)],
                  {"find": "dir_", "replace": "folder_", "mode": "exact"})
    assert s["ok"] == 2, [r.detail for r in ctx.results]
    assert (tmp_path / "folder_x").is_dir() and (tmp_path / "folder_y").is_dir()
    assert not (tmp_path / "dir_x").exists()


# ══ 4. 导入 Excel 替换文件夹名称 ══

def test_modify_folder_name_from_excel(tmp_path):
    for n in ("sub_a", "sub_b"):
        (tmp_path / n).mkdir()
    import openpyxl
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(["路径", "新名称"])
    ws.append([str(tmp_path / "sub_a"), "A区"])
    ws.append([str(tmp_path / "sub_b"), "B区"])
    xlsx = str(tmp_path / "map.xlsx")
    wb.save(xlsx)
    ctx, s = _run("modify_folder_name_from_excel", [], {"excel_path": xlsx})
    assert s["ok"] == 2, [(r.status, r.path, r.detail) for r in ctx.results]
    assert (tmp_path / "A区").is_dir() and (tmp_path / "B区").is_dir()


# ══ 5. 编排文件序号 ══

def test_create_file_index_number_prefix(tmp_path):
    names = ["a.txt", "b.txt", "c.txt"]
    _files(tmp_path, names)
    ctx, s = _run("create_file_index", [str(tmp_path / n) for n in names],
                  {"index_type": "number", "index_position": "prefix",
                   "start": 1, "step": 1, "padding": 3, "separator": "_",
                   "keep_original": True})
    assert s["ok"] == 3
    assert (tmp_path / "001_a.txt").exists() and (tmp_path / "003_c.txt").exists()


def test_create_file_index_random_no_keep(tmp_path):
    names = ["a.txt", "b.txt"]
    _files(tmp_path, names)
    ctx, s = _run("create_file_index", [str(tmp_path / n) for n in names],
                  {"index_type": "random", "index_position": "prefix",
                   "start": 1, "step": 1, "padding": 3, "separator": "_",
                   "random_length": 6, "keep_original": False})
    assert s["ok"] == 2
    left = sorted(os.path.basename(p) for p in os.listdir(tmp_path))
    assert len(left) == 2 and all(p.endswith(".txt") for p in left)
    for p in left:
        assert len(os.path.splitext(p)[0]) == 6  # 纯 6 位随机片段


# ══ 6. 编排文件夹序号 ══

def test_create_folder_index(tmp_path):
    for n in ("f1", "f2", "f3"):
        (tmp_path / n).mkdir()
    ctx, s = _run("create_folder_index", [str(tmp_path)],
                  {"index_type": "number", "index_position": "suffix",
                   "start": 10, "step": 1, "padding": 2, "separator": "-",
                   "keep_original": True})
    assert s["ok"] == 3
    assert (tmp_path / "f1-10").is_dir() and (tmp_path / "f3-12").is_dir()


# ══ 7. 按规则修改文件扩展名 ══

def test_modify_file_ext_all(tmp_path):
    names = ["x.jpg", "y.txt", "z.png"]
    _files(tmp_path, names)
    ctx, s = _run("modify_file_ext", [str(tmp_path / n) for n in names],
                  {"new_ext": "png", "ext_mode": "exact", "ext_find": ""})
    assert s["ok"] == 2 and s["skip"] == 1, [(r.status, r.path, r.detail) for r in ctx.results]
    assert (tmp_path / "x.png").exists() and (tmp_path / "y.png").exists()
    assert (tmp_path / "z.png").exists()  # 扩展名未变 -> 跳过


def test_modify_file_ext_find_scope(tmp_path):
    names = ["x.jpg", "y.txt"]
    _files(tmp_path, names)
    ctx, s = _run("modify_file_ext", [str(tmp_path / n) for n in names],
                  {"new_ext": "png", "ext_mode": "find", "ext_find": "jpg"})
    assert s["ok"] == 1 and s["skip"] == 1
    assert (tmp_path / "x.png").exists() and (tmp_path / "y.txt").exists()


def test_modify_file_ext_invalid_chars(tmp_path):
    _files(tmp_path, ["a.txt"])
    ctx, s = _run("modify_file_ext", [str(tmp_path / "a.txt")],
                  {"new_ext": "a/b", "ext_mode": "exact", "ext_find": ""})
    assert s["fail"] == 1 and "非法字符" in ctx.results[0].detail
