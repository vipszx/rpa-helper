from .excel import ExcelSheet, ExcelRow
from .utils import is_writable, cookie_list_to_str

__version__ = "0.0.4"

# upload_directory 不放进 __all__：它依赖 Windows 可选依赖 pywinauto/pyperclip，
# 若放进 __all__，`from rpa_helper import *` 会在缺少依赖时直接失败。
# 显式 `from rpa_helper import upload_directory` 仍可正常使用。
__all__ = [
    "ExcelSheet",
    "ExcelRow",
    "is_writable",
    "cookie_list_to_str",
]


def __getattr__(name):
    """惰性导入可选功能，避免 import rpa_helper 时强制加载 Windows 依赖。"""
    if name == "upload_directory":
        try:
            from .desktop import upload_directory
        except ImportError as exc:
            raise ImportError(
                "upload_directory 需要 pywinauto 和 pyperclip，请安装：\n"
                "    pip install \"rpa-helper[desktop]\"\n"
                f"原始错误: {exc}"
            ) from exc
        return upload_directory
    raise AttributeError(f"module {__name__!r} has no attribute {name!r}")
