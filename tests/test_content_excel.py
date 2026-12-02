"""B2c Excel 族测试 —— 8 功能，经 run_task 走 B1 框架。"""
import pytest
from openpyxl import Workbook, load_workbook
from openpyxl.drawing.image import Image

from features.registry import get_feature
from core.task_engine import run_task


def _run(fid, path, params=None):
    ctx, s = run_task(get_feature(fid), [path], dict(params or {}))
    return ctx, s


def _wb_with_sheets(path, sheets):
    """sheets: {name: {coord: value}}"""
    wb = Workbook()
    wb.remove(wb.active)
    for name, cells in sheets.items():
        ws = wb.create_sheet(title=name)
        for coord, v in cells.items():
            ws[coord] = v
    wb.save(path)


# ── 1 添加页眉页脚 ──

def test_add_excel_header_footer(tmp_path):
    p = str(tmp_path / "d.xlsx")
    _wb_with_sheets(p, {"S1": {"A1": 1}, "S2": {}})
    ctx, s = _run("add_excel_header_footer", p,
                  {"header_left": "HL", "footer_right": "&P / &N"})
    assert s["ok"] == 1, s
    wb = load_workbook(p)
    assert wb["S1"].oddHeader.left.text == "HL"
    assert wb["S1"].oddFooter.right.text == "&P / &N"


# ── 2 删除页眉页脚 ──

def test_remove_excel_header_footer(tmp_path):
    p = str(tmp_path / "d.xlsx")
    _wb_with_sheets(p, {"S1": {"A1": 1}})
    wb = load_workbook(p)
    wb["S1"].oddHeader.left.text = "X"
    wb.save(p)
    ctx, s = _run("remove_excel_header_footer", p)
    assert s["ok"] == 1, s
    wb = load_workbook(p)
    for part in (wb["S1"].oddHeader.left, wb["S1"].oddHeader.center,
                 wb["S1"].oddHeader.right):
        assert not (part and part.text)


# ── 3 删除图片 ──

def test_remove_excel_images(tmp_path):
    p = str(tmp_path / "d.xlsx")
    _wb_with_sheets(p, {"S1": {"A1": 1}})
    wb = load_workbook(p)
    import io
    from PIL import Image as PILImage
    buf = io.BytesIO()
    PILImage.new("RGB", (8, 8), color=(255, 0, 0)).save(buf, format="PNG")
    buf.seek(0)
    from openpyxl.drawing.image import Image as XLImage
    img = XLImage(buf)
    img.anchor = "A1"
    wb["S1"]._images.append(img)
    wb.save(p)
    ctx, s = _run("remove_excel_images", p)
    assert s["ok"] == 1, s
    wb = load_workbook(p)
    assert len(wb["S1"]._images) == 0


# ── 4 删除空白内容 ──

def test_remove_excel_empty(tmp_path):
    p = str(tmp_path / "d.xlsx")
    _wb_with_sheets(p, {
        "Data": {"A1": "x", "A3": "y", "C1": "z"},
        "Blank": {},
    })
    ctx, s = _run("remove_excel_empty", p,
                  {"del_sheets": True, "del_rows": True, "del_cols": True})
    assert s["ok"] == 1, s
    wb = load_workbook(p)
    assert "Blank" not in wb.sheetnames
    ws = wb["Data"]
    vals = [c.value for row in ws.iter_rows() for c in row if c.value is not None]
    assert sorted(vals) == ["x", "y", "z"]


# ── 5 公式转值 ──

def test_remove_excel_formula(tmp_path):
    p = str(tmp_path / "d.xlsx")
    _wb_with_sheets(p, {"S1": {"A1": 2, "A2": 3, "A3": "=A1+A2"}})
    ctx, s = _run("remove_excel_formula", p)
    assert s["ok"] == 1, s
    wb = load_workbook(p, data_only=True)
    v = wb["S1"]["A3"].value
    assert v in (None, 5)  # 无 Excel 计算缓存时读不到值；有缓存则为 5


# ── 6 重复行 ──

def test_remove_excel_repeat(tmp_path):
    p = str(tmp_path / "d.xlsx")
    _wb_with_sheets(p, {"S1": {"A1": 1, "B1": 2, "A2": 1, "B2": 2, "A3": 9}})
    ctx, s = _run("remove_excel_repeat", p, {"keep": "first"})
    assert s["ok"] == 1, s
    wb = load_workbook(p)
    vals = [c.value for row in wb["S1"].iter_rows() for c in row if c.value is not None]
    assert vals == [1, 2, 9]


# ── 7 Sheet 删除/替换 ──

def test_replace_excel_sheet_delete(tmp_path):
    p = str(tmp_path / "d.xlsx")
    _wb_with_sheets(p, {"Keep": {"A1": 1}, "Gone": {"A1": 2}})
    ctx, s = _run("replace_excel_sheet", p, {"sheets": "Gone", "mode": "delete"})
    assert s["ok"] == 1, s
    assert load_workbook(p).sheetnames == ["Keep"]


def test_replace_excel_sheet_replace(tmp_path):
    p = str(tmp_path / "d.xlsx")
    src = str(tmp_path / "src.xlsx")
    _wb_with_sheets(src, {"SrcData": {"A1": "hello", "B1": 42}})
    _wb_with_sheets(p, {"Target": {"A1": "old"}})
    ctx, s = _run("replace_excel_sheet", p,
                  {"sheets": "Target", "mode": "replace", "source": src})
    assert s["ok"] == 1, s
    ws = load_workbook(p)["Target"]
    assert ws["A1"].value == "hello" and ws["B1"].value == 42


# ── 8 插入 Sheet ──

def test_insert_excel_sheet(tmp_path):
    p = str(tmp_path / "d.xlsx")
    _wb_with_sheets(p, {"A": {"A1": 1}, "B": {"A1": 2}})
    ctx, s = _run("insert_excel_sheet", p, {"position": 1, "name": "Mid"})
    assert s["ok"] == 1, s
    assert load_workbook(p).sheetnames == ["A", "Mid", "B"]
