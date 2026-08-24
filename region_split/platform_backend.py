from __future__ import annotations

import sys


def _backend():
    if sys.platform == "win32":
        from . import com_backend

        return com_backend
    if sys.platform == "darwin":
        from . import mac_backend

        return mac_backend
    raise RuntimeError("当前版本仅支持 Windows 10/11 和 macOS。")


def read_workbook_info(*args, **kwargs):
    return _backend().read_workbook_info(*args, **kwargs)


def split_workbook(*args, **kwargs):
    return _backend().split_workbook(*args, **kwargs)


def backend_name() -> str:
    if sys.platform == "win32":
        return "Windows Excel/WPS"
    if sys.platform == "darwin":
        return "macOS Microsoft Excel"
    return "Unsupported"
