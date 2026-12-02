"""生成 FileForge 应用图标：assets/fileforge.svg → PNG 256/64/32 + ico。

复用仓库 B4 的 SVG 渲染链（svglib→reportlab→PyMuPDF 栅格化），
再由 Pillow 缩放出小尺寸并打包 .ico。运行：python scripts/make_icon.py
"""

import io
import os
import sys

sys.path.insert(0, os.path.join(os.path.dirname(__file__), ".."))

from svglib.svglib import svg2rlg          # noqa: E402
from reportlab.graphics import renderPDF   # noqa: E402
import pymupdf                             # noqa: E402
from PIL import Image                      # noqa: E402

ROOT = os.path.join(os.path.dirname(__file__), "..")
SVG_PATH = os.path.join(ROOT, "assets", "fileforge.svg")
OUT_DIR = os.path.join(ROOT, "assets")

SIZES = [256, 64, 32]


def render_svg_to_png_bytes(size):
    drawing = svg2rlg(SVG_PATH)
    if drawing is None:
        raise RuntimeError("SVG 解析失败")
    pdf = renderPDF.drawToString(drawing)
    scale = size / max(drawing.width, drawing.height)
    doc = pymupdf.open(stream=pdf, filetype="pdf")
    pix = doc[0].get_pixmap(matrix=pymupdf.Matrix(scale, scale), alpha=False)
    return pix.tobytes("png")


def main():
    images = {}
    for size in SIZES:
        img = Image.open(io.BytesIO(render_svg_to_png_bytes(size))).convert("RGB")
        img.save(os.path.join(OUT_DIR, f"fileforge_{size}.png"))
        images[size] = img
    # .ico 给 PyInstaller --icon（含 16px 便于资源管理器小图）
    images[256].resize((16, 16), Image.LANCZOS)
    images[256].save(
        os.path.join(OUT_DIR, "fileforge.ico"),
        sizes=[(256, 256), (64, 64), (32, 32), (16, 16)],
    )
    print("icons written to", OUT_DIR)


if __name__ == "__main__":
    main()
