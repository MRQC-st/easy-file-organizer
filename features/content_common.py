"""B2「文件内容」族共用工具 —— 撤销备份、页码规格解析、编码检测、二维码识别。

content_text / content_word / content_excel / content_ppt / content_pdf /
content_dispatch 均从此处取共用件，避免各模块重复实现。

撤销约定（沿用 B1 core.undo）：
- 就地修改（原地写回原路径）：执行前把原件备份到系统临时目录，
  汇总为一个 action="restore" 的 UndoOp（撤销 = 用备份覆盖原件）。
- 纯生成（新建文件）：登记新建路径，汇总为一个 action="delete" 的 UndoOp
  （撤销 = 删除新建文件）。
同一 run_task 内优先 restore；二者混合时只登记 restore（安全优先）。
"""

import io
import os
import shutil
import tempfile
import uuid

from core.undo import UndoOp


class RunUndo:
    """一次 run_task 内的撤销账本。"""

    def __init__(self, ctx, desc):
        self.ctx = ctx
        self.desc = desc
        self._backups = []    # [(orig, backup)]
        self._created = []    # [path]
        self._backed = set()
        self._tmp_dir = None

    def backup(self, path):
        """就地修改前调用；同一路径同轮只备份一次（保留最初原件）。"""
        if path in self._backed:
            return
        self._backed.add(path)
        if self._tmp_dir is None:
            self._tmp_dir = os.path.join(
                tempfile.gettempdir(),
                "efe_undo_%s_%s" % (os.getpid(), uuid.uuid4().hex[:8]))
            os.makedirs(self._tmp_dir, exist_ok=True)
        backup = os.path.join(
            self._tmp_dir,
            "%s_%s" % (uuid.uuid4().hex[:12], os.path.basename(path)))
        shutil.copy2(path, backup)
        self._backups.append((path, backup))

    def created(self, path):
        """登记本轮新建的文件（撤销时删除）。"""
        self._created.append(path)

    def finalize(self, changed=True):
        """按本轮实际改动生成 ctx.undo_op；无改动不登记。"""
        if not changed:
            return
        if self._backups:
            op = UndoOp("%s（还原 %d 个文件）" % (self.desc, len(self._backups)),
                        action="restore", backups=self._backups)
        elif self._created:
            op = UndoOp("%s（删除 %d 个新建文件）" % (self.desc, len(self._created)),
                        action="delete", pairs=[(None, p) for p in self._created])
        else:
            return
        self.ctx.undo_op = op


def save_inplace(ctx, undo, path, produce, closer=None):
    """produce(out_path) 写出新内容 -> 原子替换原文件；先备份原文件进撤销账本。

    closer（可选）: 替换前调用的可调用对象（如 PyMuPDF doc.close）——
    Windows 上原文件句柄还开着时 os.replace 会 WinError 5。
    成功返回 True；异常走 ctx.fail 并清理临时文件、返回 False。
    """
    tmp = path + ".__efe_tmp__"
    try:
        undo.backup(path)
        produce(tmp)
        if closer is not None:
            closer()
        os.replace(tmp, path)
        return True
    except Exception as e:
        try:
            if closer is not None:
                closer()  # produce 失败时也要释放句柄（失败路径不关句柄会泄漏）
        except Exception:
            pass
        try:
            if os.path.exists(tmp):
                os.remove(tmp)
        except OSError:
            pass
        ctx.fail(path, "写入失败: %s" % e)
        return False


def parse_page_spec(spec, total, allow_all=False):
    """解析页码规格 "1,3,5-8" / "all" -> (1-based 页码升序列表, 错误信息)。

    total 为文档总页数（替换/删除前）。越界或格式错误返回 (None, err)。
    """
    spec = str(spec or "").strip()
    if not spec:
        return None, "请填写页码（如 1,3,5-8）或 all"
    if spec.lower() == "all":
        if not allow_all:
            return None, "该操作不支持 all"
        return list(range(1, total + 1)), None
    out = set()
    for part in spec.split(","):
        part = part.strip()
        if not part:
            continue
        if "-" in part and not part.lstrip("-").isdigit():
            a, _, b = part.partition("-")
            try:
                a, b = int(a), int(b)
            except ValueError:
                return None, "页码段格式无效: %s" % part
            if a < 1 or b < a:
                return None, "页码段无效: %s" % part
            if b > total:
                return None, "页码 %s 超出范围（共 %d 页）" % (part, total)
            out.update(range(a, b + 1))
        else:
            try:
                p = int(part)
            except ValueError:
                return None, "页码格式无效: %s" % part
            if p < 1:
                return None, "页码须为 ≥1: %s" % part
            if p > total:
                return None, "页码 %d 超出范围（共 %d 页）" % (p, total)
            out.add(p)
    if not out:
        return None, "未解析到有效页码"
    return sorted(out), None


def detect_encoding(data):
    """按 chardet 探测字节流的编码名；探测不了返回 'utf-8'。"""
    try:
        import chardet
        d = chardet.detect(data[:200000] if len(data) > 200000 else data)
        enc = (d.get("encoding") or "utf-8")
        try:
            "t".encode(enc)
            return enc
        except (LookupError, TypeError):
            return "utf-8"
    except ImportError:
        return "utf-8"


def read_text(path, enc):
    """按指定编码读文本；enc='auto'/空 时自动探测。返回 (text, 实际编码)。"""
    with open(path, "rb") as f:
        data = f.read()
    if not enc or enc == "auto":
        enc = detect_encoding(data)
    return data.decode(enc), enc


# 文本族可用编码（与 wodeabc 一致：UTF-8 / GBK / GB2312 / BIG5 等）
TEXT_ENCODINGS = [
    ("auto", "自动检测"),
    ("utf-8-sig", "UTF-8 (BOM)"),
    ("utf-8", "UTF-8"),
    ("gbk", "GBK"),
    ("gb2312", "GB2312"),
    ("big5", "Big5"),
    ("utf-16", "UTF-16"),
    ("ascii", "ASCII"),
    ("latin-1", "Latin-1"),
]

# 写入侧不使用 auto
WRITE_ENCODINGS = [e for e in TEXT_ENCODINGS if e[0] != "auto"]


def image_contains_qr(blob):
    """图片字节（png/jpg/jpeg/gif/bmp）中是否含二维码。

    pyzbar 懒加载；缺库或识别失败一律返回 False（保守：不误删普通图片）。
    """
    try:
        from PIL import Image
        try:
            from pyzbar.pyzbar import decode as _decode
        except ImportError:
            from pyzbar import decode as _decode
        img = Image.open(io.BytesIO(blob)).convert("RGB")
        if img.width < 32 or img.height < 32:
            return False
        return bool(_decode(img))
    except Exception:
        return False
