"""注册全部功能模块 —— app 启动时 import 本包即可。

后续批次：新建 features/<batch>.py，在文件底部 register()，
再在本文件加一行 import 即可接入全部 UI/引擎。
"""

from features import file_name  # noqa: F401  B1: 文件名称 7 功能
from features import content_text  # noqa: F401  B2a: 文本族 5 功能
from features import content_word  # noqa: F401  B2b: Word 族 9 功能
from features import content_excel  # noqa: F401  B2c: Excel 族 8 功能
from features import content_ppt  # noqa: F401  B2d: PPT 族 5 功能
from features import content_pdf  # noqa: F401
from features import content_dispatch  # noqa: F401  B2e: PDF 族 8 功能
from features import extract_data  # noqa: F401  B3: 数据提取 5 功能
from features import file_property  # noqa: F401  B3: 文件属性 7 功能
from features import format_convert  # noqa: F401  B4: 格式转换 13 功能
from features import merge_split  # noqa: F401  B5: 合并拆分 13 功能
from features import image_tools  # noqa: F401  B6: 图片处理 3 功能
from features import compress_zip  # noqa: F401  B6: 压缩解压 7 功能
from features import watermark  # noqa: F401  B6: 文件水印 9 功能
from features import misc_tools  # noqa: F401  B7a: 其它 15 功能


def load_all():
    """触发全部注册；返回注册表引用便于测试。"""
    from features import registry
    return registry
