"""B6「图片处理」族测试 —— 3 个功能，经 run_task 走 B1 框架。"""
import io
import os

from PIL import Image

from features.registry import get_feature


def _run(fid, *paths, **params):
    from core.task_engine import run_task
    ctx, s = run_task(get_feature(fid), list(paths), dict(params or {}))
    return ctx, s


def _noise_jpg(path, w=600, h=400, quality=95):
    im = Image.effect_noise((w, h), 50).convert("RGB")
    im.save(str(path), "JPEG", quality=quality)


def _png(path, w=100, h=60):
    Image.new("RGB", (w, h), (200, 30, 30)).save(str(path), "PNG")


def _animated_gif(path):
    frames = [Image.effect_noise((80, 80), 50).convert("P", palette=Image.ADAPTIVE)
              for _ in range(3)]
    frames[0].save(str(path), "GIF", save_all=True, append_images=frames[1:])


def _png_optimized(path, w=100, h=60):
    """已 optimize 的 PNG：再压缩无收益，触发保留原文件分支。"""
    Image.new("RGB", (w, h), (200, 30, 30)).save(str(path), "PNG", optimize=True)


# ── 图片压缩 ──

def test_compress_shrinks_jpeg(tmp_path):
    p = tmp_path / "a.jpg"
    _noise_jpg(p)
    old = os.path.getsize(p)
    ctx, s = _run("image_compress", str(p), quality=40)
    assert s["ok"] == 1
    assert os.path.getsize(p) < old


def test_compress_no_gain_keeps_original(tmp_path):
    p = tmp_path / "a.png"
    _png_optimized(p)
    data = p.read_bytes()
    ctx, s = _run("image_compress", str(p), quality=40)
    assert s["ok"] == 1
    assert "保留原文件" in ctx.results[0].detail
    assert p.read_bytes() == data  # 未写回


def test_compress_max_side(tmp_path):
    p = tmp_path / "big.png"
    _png(p, 400, 200)
    ctx, s = _run("image_compress", str(p), quality=80, max_side=100)
    assert s["ok"] == 1
    with Image.open(p) as im:
        assert max(im.size) == 100


def test_compress_skips_animated_gif(tmp_path):
    p = tmp_path / "anim.gif"
    _animated_gif(p)
    ctx, s = _run("image_compress", str(p))
    assert s["skip"] == 1 and "动态图" in ctx.results[0].detail


def test_compress_bad_quality_fails_all(tmp_path):
    p = tmp_path / "a.jpg"
    _noise_jpg(p, 40, 40)
    ctx, s = _run("image_compress", str(p), quality=0)
    assert s["fail"] == 1 and "画质" in ctx.results[0].detail


# ── 图片编辑 ──

def test_edit_rotates(tmp_path):
    p = tmp_path / "a.png"
    _png(p, 100, 60)
    ctx, s = _run("image_edit", str(p), rotate=90)
    assert s["ok"] == 1
    with Image.open(p) as im:
        assert im.size == (60, 100)


def test_edit_crop(tmp_path):
    p = tmp_path / "a.png"
    _png(p, 100, 60)
    ctx, s = _run("image_edit", str(p), crop="0,0,50,25")
    assert s["ok"] == 1
    with Image.open(p) as im:
        assert im.size == (50, 25)


def test_edit_flip_horizontal(tmp_path):
    p = tmp_path / "a.png"
    base = Image.new("RGB", (4, 1))
    base.putpixel((0, 0), (255, 0, 0))
    base.putpixel((3, 0), (0, 0, 255))
    base.save(p, "PNG")
    ctx, s = _run("image_edit", str(p), flip="horizontal")
    assert s["ok"] == 1
    with Image.open(p) as im:
        assert im.getpixel((0, 0)) == (0, 0, 255)
        assert im.getpixel((3, 0)) == (255, 0, 0)


def test_edit_noop_skips(tmp_path):
    p = tmp_path / "a.png"
    _png(p, 30, 30)
    ctx, s = _run("image_edit", str(p))
    assert s["skip"] == 1


def test_edit_crop_out_of_range_fails(tmp_path):
    p = tmp_path / "a.png"
    _png(p, 30, 30)
    ctx, s = _run("image_edit", str(p), crop="0,0,50,50")
    assert s["fail"] == 1 and "超出" in ctx.results[0].detail


# ── 颜色模型转换 ──

def test_color_gray_inplace(tmp_path):
    p = tmp_path / "a.png"
    _png(p, 40, 40)
    ctx, s = _run("image_color_convert", str(p), target="gray")
    assert s["ok"] == 1
    with Image.open(p) as im:
        assert im.mode == "L"


def test_color_same_mode_skips(tmp_path):
    p = tmp_path / "a.jpg"
    _noise_jpg(p, 30, 30)
    ctx, s = _run("image_color_convert", str(p), target="rgb")
    assert s["skip"] == 1


def test_color_cmyk_jpeg_inplace(tmp_path):
    p = tmp_path / "a.jpg"
    _noise_jpg(p, 40, 40)
    ctx, s = _run("image_color_convert", str(p), target="cmyk")
    assert s["ok"] == 1
    with Image.open(p) as im:
        assert im.mode == "CMYK"


def test_color_cmyk_png_creates_jpg(tmp_path):
    p = tmp_path / "a.png"
    _png(p, 40, 40)
    ctx, s = _run("image_color_convert", str(p), target="cmyk")
    assert s["ok"] == 1
    out = tmp_path / "a.jpg"
    assert out.exists()
    with Image.open(out) as im:
        assert im.mode == "CMYK"


def test_color_cmyk_png_name_collision(tmp_path):
    # a.jpg 已存在时转存 a(1).jpg，不覆盖
    p = tmp_path / "a.png"
    _png(p, 40, 40)
    other = tmp_path / "a.jpg"
    _noise_jpg(other, 10, 10)
    ctx, s = _run("image_color_convert", str(p), target="cmyk")
    assert s["ok"] == 1
    assert (tmp_path / "a(1).jpg").exists()
