"""结果/清单导出统一入口 —— TXT / CSV / Excel(openpyxl 可选)。"""

import csv
import os


def export_rows(rows, path, headers=None):
    """rows: [(c1, c2, ...), ...]。按扩展名分流 txt/csv/xlsx。返回行数。"""
    ext = os.path.splitext(path)[1].lower()
    if ext == ".csv":
        with open(path, "w", encoding="utf-8-sig", newline="") as f:
            w = csv.writer(f)
            if headers:
                w.writerow(headers)
            w.writerows(rows)
    elif ext in (".xlsx", ".xlsm"):
        try:
            from openpyxl import Workbook
        except ImportError:
            raise RuntimeError("需要 openpyxl 才能导出 Excel：pip install openpyxl")
        wb = Workbook()
        ws = wb.active
        ws.title = "导出"
        if headers:
            ws.append(headers)
        for row in rows:
            ws.append(list(row))
        wb.save(path)
    else:
        with open(path, "w", encoding="utf-8") as f:
            if headers:
                f.write("\t".join(headers) + "\n")
            for row in rows:
                f.write("\t".join(str(c) for c in row) + "\n")
    return len(rows)


def read_table(path, sheet=None):
    """读表格（Excel 用 openpyxl，其余按 CSV/TSV）。返回 [行元组...]，首行视为表头跳过判定交给调用方。

    Excel 约定：A 列 = 路径/原值，B 列 = 新值（字符串读入，避免 Excel 把纯数字转数值）。
    """
    ext = os.path.splitext(path)[1].lower()
    if ext in (".xlsx", ".xlsm"):
        try:
            from openpyxl import load_workbook
        except ImportError:
            raise RuntimeError("需要 openpyxl 才能读取 Excel：pip install openpyxl")
        wb = load_workbook(path, read_only=True, data_only=True)
        ws = wb[sheet] if sheet else wb.active
        rows = []
        for row in ws.iter_rows(values_only=True):
            vals = ["" if v is None else str(v) for v in row]
            while vals and vals[-1] == "":
                vals.pop()
            rows.append(tuple(vals))
        wb.close()
        return rows
    # csv / txt
    with open(path, "r", encoding="utf-8-sig") as f:
        import csv as _csv
        rows = []
        for row in _csv.reader(f):
            vals = [v for v in row]
            while vals and vals[-1] == "":
                vals.pop()
            rows.append(tuple(vals))
        return rows
