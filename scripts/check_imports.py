"""构建前置自检：验证当前 Python 环境可 import 全部运行关键库。

供 scripts/build_exe.ps1 在严格 requirements 安装失败（新 Python 无旧钉版轮子）时
回退使用；任何一个缺失即非零退出。运行：python scripts/check_imports.py
"""

import importlib
import sys

# 模块名 = requirements.txt 对应依赖的 import 名
REQUIRED = [
    "customtkinter", "PIL", "openpyxl", "lxml", "chardet", "pyzbar",
    "docx", "pptx", "pymupdf", "pypdf", "pikepdf", "py7zr",
    "msoffcrypto", "svglib", "reportlab", "ezdxf", "markdown",
]

missing = []
for name in REQUIRED:
    try:
        importlib.import_module(name)
    except Exception as e:
        missing.append(f"{name}: {e}")

if missing:
    print("MISSING:")
    for m in missing:
        print("  -", m)
    sys.exit(1)
print(f"all {len(REQUIRED)} runtime deps importable (python {sys.version.split()[0]})")
