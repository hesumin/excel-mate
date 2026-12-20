"""主窗口：左侧侧边栏按功能切换页面，右侧显示当前功能页。

功能页面统一由 app/features/registry.py 登记，主窗口只负责导航、
全局的文件拖放/快捷键转发和状态栏。
"""

from __future__ import annotations

import os

from PySide6.QtCore import QSettings, QSize, Qt
from PySide6.QtGui import QIcon, QKeySequence, QShortcut
from PySide6.QtWidgets import (
    QFrame,
    QHBoxLayout,
    QLabel,
    QListWidget,
    QListWidgetItem,
    QMainWindow,
    QMessageBox,
    QProgressBar,
    QStackedWidget,
    QVBoxLayout,
    QWidget,
)

from app import APP_NAME
from app.features import FeaturePage, get_features
from app.paths import resource_path
from app.services.excel_reader import is_supported


class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle(APP_NAME)
        self.setAcceptDrops(True)
        self.resize(1240, 800)
        self.setMinimumSize(1060, 680)

        self._settings = QSettings(APP_NAME, APP_NAME)
        self._pages: list[FeaturePage] = []

        self._build_ui()

        geometry = self._settings.value("geometry")
        if geometry:
            self.restoreGeometry(geometry)

    # ---------- 界面搭建 ----------

    def _build_ui(self) -> None:
        central = QWidget()
        root = QHBoxLayout(central)
        root.setContentsMargins(0, 0, 0, 0)
        root.setSpacing(0)
        self.setCentralWidget(central)

        root.addWidget(self._build_sidebar())

        content = QWidget()
        content.setObjectName("Content")
        content_layout = QVBoxLayout(content)
        content_layout.setContentsMargins(28, 24, 28, 18)
        self._stack = QStackedWidget()
        content_layout.addWidget(self._stack)
        root.addWidget(content, 1)

        # 状态栏
        self._busy_bar = QProgressBar()
        self._busy_bar.setRange(0, 0)
        self._busy_bar.setFixedSize(140, 4)
        self._busy_bar.setTextVisible(False)
        self._busy_bar.hide()
        self.statusBar().addPermanentWidget(self._busy_bar)
        self.statusBar().showMessage("就绪")

        # 按注册表创建各功能页面
        for feature in get_features():
            page = feature.factory()
            page.status_message.connect(self.statusBar().showMessage)
            page.busy_changed.connect(self.set_busy)
            self._pages.append(page)
            self._stack.addWidget(page)

            item = QListWidgetItem(feature.title)
            item.setSizeHint(QSize(0, 38))
            item.setToolTip(feature.description)
            self._nav.addItem(item)

        self._nav.currentRowChanged.connect(self._on_nav_changed)
        if self._pages:
            self._nav.setCurrentRow(0)

        QShortcut(QKeySequence("Ctrl+O"), self).activated.connect(self._choose_file)

    def _build_sidebar(self) -> QFrame:
        sidebar = QFrame()
        sidebar.setObjectName("Sidebar")
        sidebar.setFixedWidth(212)
        layout = QVBoxLayout(sidebar)
        layout.setContentsMargins(16, 22, 16, 16)
        layout.setSpacing(0)

        brand = QHBoxLayout()
        brand.setSpacing(10)
        icon = QIcon(resource_path(os.path.join("resources", "icon.ico")))
        if not icon.isNull():
            icon_label = QLabel()
            icon_label.setPixmap(icon.pixmap(QSize(32, 32)))
            icon_label.setFixedSize(32, 32)
            brand.addWidget(icon_label)

        brand_text = QVBoxLayout()
        brand_text.setSpacing(0)
        name = QLabel(APP_NAME)
        name.setObjectName("BrandName")
        subtitle = QLabel("本地表格处理工具")
        subtitle.setObjectName("BrandSub")
        brand_text.addWidget(name)
        brand_text.addWidget(subtitle)
        brand.addLayout(brand_text)
        brand.addStretch(1)
        layout.addLayout(brand)
        layout.addSpacing(28)

        section = QLabel("功能")
        section.setObjectName("NavSection")
        layout.addWidget(section)
        layout.addSpacing(6)

        self._nav = QListWidget()
        self._nav.setObjectName("NavList")
        self._nav.setFrameShape(QFrame.Shape.NoFrame)
        self._nav.setSpacing(4)
        self._nav.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        self._nav.setFocusPolicy(Qt.FocusPolicy.NoFocus)
        layout.addWidget(self._nav)

        layout.addStretch(1)
        footer = QLabel("所有处理均在本机完成")
        footer.setObjectName("BrandSub")
        layout.addWidget(footer)
        return sidebar

    # ---------- 导航与状态 ----------

    def _on_nav_changed(self, index: int) -> None:
        if 0 <= index < len(self._pages):
            self._stack.setCurrentIndex(index)

    def _current_page(self) -> FeaturePage | None:
        widget = self._stack.currentWidget()
        return widget if isinstance(widget, FeaturePage) else None

    def set_busy(self, busy: bool, message: str = "") -> None:
        self._busy_bar.setVisible(busy)
        if message:
            self.statusBar().showMessage(message)

    # ---------- 对外操作 ----------

    def open_path(self, path: str) -> None:
        page = self._current_page()
        if page is not None:
            page.open_path(path)

    def _choose_file(self) -> None:
        page = self._current_page()
        if page is not None:
            page.choose_file()

    # ---------- 拖放文件 ----------

    @staticmethod
    def _droppable_path(mime) -> str | None:
        if not mime.hasUrls():
            return None
        for url in mime.urls():
            if url.isLocalFile():
                path = url.toLocalFile()
                if os.path.isfile(path) and is_supported(path):
                    return path
        return None

    def dragEnterEvent(self, event) -> None:
        if self._droppable_path(event.mimeData()):
            event.acceptProposedAction()
        else:
            event.ignore()

    def dragMoveEvent(self, event) -> None:
        if self._droppable_path(event.mimeData()):
            event.acceptProposedAction()
        else:
            event.ignore()

    def dropEvent(self, event) -> None:
        path = self._droppable_path(event.mimeData())
        if path is None:
            QMessageBox.warning(self, "无法打开", "仅支持拖入 .xlsx、.xlsm 和 .csv 文件。")
            return
        event.acceptProposedAction()
        self.open_path(path)

    # ---------- 关闭 ----------

    def closeEvent(self, event) -> None:
        self._settings.setValue("geometry", self.saveGeometry())
        for page in self._pages:
            page.shutdown()
        super().closeEvent(event)
