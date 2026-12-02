"""注册全部功能模块 —— app 启动时 import 本包即可。

后续批次：新建 features/<batch>.py，在文件底部 register()，
再在本文件加一行 import 即可接入全部 UI/引擎。
"""

from features import file_name  # noqa: F401  B1: 文件名称 7 功能


def load_all():
    """触发全部注册；返回注册表引用便于测试。"""
    from features import registry
    return registry
