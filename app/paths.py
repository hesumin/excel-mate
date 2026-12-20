"""资源路径：兼容源码运行和打包成 exe 两种方式。"""

from __future__ import annotations

import os
import sys


def resource_path(relative: str) -> str:
    base = getattr(sys, "_MEIPASS", None) or os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
    return os.path.join(base, relative)
