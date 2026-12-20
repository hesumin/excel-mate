"""功能页面的基类。

主窗口通过侧边栏切换不同的功能页面，每个新功能写一个 FeaturePage 子类，
再在 registry.py 里登记即可。
"""

from __future__ import annotations

from PySide6.QtCore import Signal
from PySide6.QtWidgets import QWidget


class FeaturePage(QWidget):
    # 页面想在底部状态栏显示的提示文字
    status_message = Signal(str)
    # 是否正在处理（True 时状态栏显示进度条）及提示文字
    busy_changed = Signal(bool, str)

    def open_path(self, path: str) -> None:
        """打开指定文件，例如通过拖放或启动参数传入。"""
        raise NotImplementedError

    def choose_file(self) -> None:
        """弹出文件选择框，例如 Ctrl+O。"""

    def shutdown(self) -> None:
        """窗口关闭时调用，用于取消后台任务。"""
