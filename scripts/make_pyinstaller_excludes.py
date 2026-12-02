"""生成 PyInstaller 排除清单：排除与本项目无关的全部第三方顶层包。

背景：markdown 包使用 importlib.metadata 注册扩展，PyInstaller 检测到后会把
当前环境中所有发行版的入口模块（gradio/yt_dlp/transformers 等 console_scripts
及其依赖闭包，可达 4 万+ 模块）拖进分析图，打包慢到不可用且产物膨胀。

做法：静态扫描本项目源码的全部 import（含函数内条件 import）+ 运行时 import
闭包，得到「保留顶层包集合」；site-packages 里其余第三方顶层包全部
--exclude-module。产物写到 scripts/pyinstaller_excludes.txt（每行一个包名），
build_exe.ps1 读取。运行：python scripts/make_pyinstaller_excludes.py
"""

import ast
import importlib
import importlib.util
import os
import site
import sys

ROOT = os.path.join(os.path.dirname(__file__), "..")
OUT = os.path.join(os.path.dirname(__file__), "pyinstaller_excludes.txt")
SRC_FILES = ["app.py", "main.py", "utils.py"] + [
    "tabs_%s.py" % n for n in ("rename", "classify", "cleanup", "export", "file_ops", "features")
]
for sub in ("features", "core"):
    d = os.path.join(ROOT, sub)
    SRC_FILES += [os.path.join(sub, f) for f in os.listdir(d) if f.endswith(".py")]

OUR_TOPS = {"app", "tabs_rename", "tabs_classify", "tabs_cleanup", "tabs_export",
            "tabs_file_ops", "tabs_features", "features", "core", "utils"}


def _collect_import_names(path):
    with open(path, encoding="utf-8") as f:
        tree = ast.parse(f.read())
    names = set()
    for node in ast.walk(tree):
        if isinstance(node, ast.Import):
            for a in node.names:
                names.add(a.name.split(".")[0])
        elif isinstance(node, ast.ImportFrom):
            if node.module and node.level == 0:
                names.add(node.module.split(".")[0])
    return names


def _site_tops():
    """site-packages 里的全部可导入顶层名。"""
    tops = set()
    for sp in site.getsitepackages() + [site.getusersitepackages()]:
        if not os.path.isdir(sp):
            continue
        for entry in os.listdir(sp):
            if entry.endswith((".dist-info", ".egg-info", ".egg-link", ".pth")):
                continue
            tops.add(entry[:-3] if entry.endswith(".py") else entry)
    return tops


def main():
    our_tops = set(OUR_TOPS)
    third_party = set()
    for rel in SRC_FILES:
        for name in _collect_import_names(os.path.join(ROOT, rel)):
            if name in our_tops or name.startswith("_"):
                continue
            spec = importlib.util.find_spec(name)
            if spec is not None:
                third_party.add(name)

    # 显式直依（check_imports.py 清单）兜底，防止动态 import 漏检
    third_party.update([
        "customtkinter", "PIL", "openpyxl", "lxml", "chardet", "pyzbar",
        "docx", "pptx", "pymupdf", "fitz", "pypdf", "pikepdf", "py7zr",
        "msoffcrypto", "svglib", "reportlab", "ezdxf", "markdown",
        # 仅在使用时才 import 的写时依赖，运行时闭包探测不到，显式兜底
        "et_xmlfile", "tzdata",
    ])

    # 依赖闭包：import 全部保留包，取实际加载模块的顶层名
    keep = set(third_party)
    for name in sorted(third_party):
        try:
            importlib.import_module(name)
        except Exception:
            pass  # 可选依赖缺失不阻断
    for m in list(sys.modules):
        keep.add(m.split(".")[0])

    stdlib = set(sys.stdlib_module_names)
    excludes = sorted(_site_tops() - keep - stdlib - our_tops)
    excludes = [e for e in excludes if e and not e.startswith("_")]

    with open(OUT, "w", encoding="utf-8") as f:
        f.write("\n".join(excludes) + "\n")
    print("keep tops:", ", ".join(sorted(keep - stdlib - our_tops)))
    print(f"excludes {len(excludes)} -> {OUT}")


if __name__ == "__main__":
    main()
