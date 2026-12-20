"""Excel Mate 程序入口。"""

from __future__ import annotations

import logging
import os
import sys
import traceback
from logging.handlers import RotatingFileHandler

from PySide6.QtGui import QColor, QIcon, QPalette
from PySide6.QtWidgets import QApplication, QMessageBox

from app.services.excel_reader import is_supported
from app.ui.main_window import APP_NAME, MainWindow
from app.ui.style import STYLE_SHEET


def resource_path(relative: str) -> str:
    """兼容源码运行和打包成 exe 两种方式。"""
    base = getattr(sys, "_MEIPASS", None) or os.path.dirname(os.path.abspath(__file__))
    return os.path.join(base, relative)


def log_file_path() -> str:
    base = os.environ.get("LOCALAPPDATA") or os.path.expanduser("~")
    return os.path.join(base, "ExcelMate", "excel-mate.log")


def setup_logging() -> None:
    path = log_file_path()
    os.makedirs(os.path.dirname(path), exist_ok=True)
    handler = RotatingFileHandler(path, maxBytes=1_000_000, backupCount=2, encoding="utf-8")
    handler.setFormatter(logging.Formatter("%(asctime)s %(levelname)s %(name)s: %(message)s"))
    root = logging.getLogger()
    root.setLevel(logging.INFO)
    root.addHandler(handler)

    # 打包成不带控制台的 exe 后，标准输出为 None，给它一个安全的替代
    if sys.stdout is None:
        sys.stdout = open(os.devnull, "w")
    if sys.stderr is None:
        sys.stderr = sys.stdout


def install_excepthook() -> None:
    def hook(exc_type, exc_value, exc_tb) -> None:
        logging.getLogger().error(
            "未处理的异常:\n%s", "".join(traceback.format_exception(exc_type, exc_value, exc_tb))
        )
        try:
            QMessageBox.warning(
                None,
                "程序出错",
                f"程序遇到未处理的错误，详细信息已写入日志文件：\n{log_file_path()}\n\n{exc_value}",
            )
        except Exception:
            pass

    sys.excepthook = hook


def _light_palette() -> QPalette:
    palette = QPalette()
    colors = {
        QPalette.ColorRole.Window: "#f4f5f7",
        QPalette.ColorRole.WindowText: "#1f2937",
        QPalette.ColorRole.Base: "#ffffff",
        QPalette.ColorRole.AlternateBase: "#f8f9fb",
        QPalette.ColorRole.Text: "#1f2937",
        QPalette.ColorRole.Button: "#ffffff",
        QPalette.ColorRole.ButtonText: "#1f2937",
        QPalette.ColorRole.Highlight: "#2f6fed",
        QPalette.ColorRole.HighlightedText: "#ffffff",
        QPalette.ColorRole.ToolTipBase: "#ffffff",
        QPalette.ColorRole.ToolTipText: "#1f2937",
        QPalette.ColorRole.PlaceholderText: "#9ca3af",
        QPalette.ColorRole.Mid: "#d1d5db",
        QPalette.ColorRole.Dark: "#9ca3af",
    }
    for role, color in colors.items():
        palette.setColor(role, QColor(color))
    return palette


def main() -> int:
    setup_logging()
    app = QApplication(sys.argv)
    app.setApplicationName(APP_NAME)
    app.setOrganizationName(APP_NAME)
    app.setStyle("Fusion")
    app.setPalette(_light_palette())
    app.setStyleSheet(STYLE_SHEET)

    icon = QIcon(resource_path(os.path.join("resources", "icon.ico")))
    if not icon.isNull():
        app.setWindowIcon(icon)

    install_excepthook()
    window = MainWindow()
    window.show()

    # 支持把文件路径作为启动参数直接打开
    if len(sys.argv) > 1 and is_supported(sys.argv[1]) and os.path.isfile(sys.argv[1]):
        window.open_path(sys.argv[1])
    return app.exec()


if __name__ == "__main__":
    sys.exit(main())
