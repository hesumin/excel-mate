"""主窗口：文件选择、统计卡片、页签列表和数据预览的组装与联动。"""

from __future__ import annotations

import os

from PySide6.QtCore import QSettings, QSize, Qt, QTimer
from PySide6.QtGui import QKeySequence, QShortcut
from PySide6.QtWidgets import (
    QCheckBox,
    QFileDialog,
    QFrame,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QMainWindow,
    QMessageBox,
    QProgressBar,
    QPushButton,
    QSplitter,
    QStackedWidget,
    QVBoxLayout,
    QWidget,
)

from app.services.excel_reader import (
    PREVIEW_ROWS,
    SheetInfo,
    WorkbookMeta,
    is_supported,
    read_sheet_page,
    read_workbook_meta,
)
from app.ui.data_table import DataTableView
from app.ui.sheet_list import SheetList
from app.workers.load_worker import LoadWorker

APP_NAME = "Excel Mate"
_FILE_FILTER = "Excel 文件 (*.xlsx *.xlsm *.csv);;所有文件 (*)"
_FIRST_CHUNK = 1000
_MAX_CHUNK = 50000


def _human_size(size: int) -> str:
    value = float(size)
    for unit in ("B", "KB", "MB", "GB"):
        if value < 1024 or unit == "GB":
            return f"{value:.0f} {unit}" if unit == "B" else f"{value:.1f} {unit}"
        value /= 1024
    return f"{size} B"


class StatCard(QFrame):
    """统计卡片：一行说明文字加一个大数字。"""

    def __init__(self, title: str, parent=None):
        super().__init__(parent)
        self.setObjectName("Card")
        self.setMinimumSize(QSize(190, 84))
        layout = QVBoxLayout(self)
        layout.setContentsMargins(18, 12, 18, 12)
        layout.setSpacing(2)
        title_label = QLabel(title)
        title_label.setObjectName("CardTitle")
        self._value_label = QLabel("—")
        self._value_label.setObjectName("CardValue")
        layout.addWidget(title_label)
        layout.addWidget(self._value_label)

    def set_value(self, text: str) -> None:
        self._value_label.setText(text)


class ElidedLabel(QLabel):
    """路径过长时在中间显示省略号，完整内容放在悬停提示里。"""

    def __init__(self, text: str = "", parent=None):
        super().__init__(parent)
        self._full_text = ""
        self.setText(text)

    def setText(self, text: str) -> None:
        self._full_text = text
        self.setToolTip(text)
        self._refresh()

    def resizeEvent(self, event) -> None:
        super().resizeEvent(event)
        self._refresh()

    def _refresh(self) -> None:
        elided = self.fontMetrics().elidedText(
            self._full_text, Qt.TextElideMode.ElideMiddle, max(self.width() - 4, 1)
        )
        super().setText(elided)


class SearchBox(QLineEdit):
    """搜索框：忽略拖放，让拖进来的文件交给主窗口处理。"""

    def dragEnterEvent(self, event) -> None:
        event.ignore()

    def dragMoveEvent(self, event) -> None:
        event.ignore()

    def dropEvent(self, event) -> None:
        event.ignore()


class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle(APP_NAME)
        self.setAcceptDrops(True)
        self.resize(1200, 780)

        self._settings = QSettings(APP_NAME, APP_NAME)
        self._meta: WorkbookMeta | None = None
        self._current_sheet: SheetInfo | None = None
        self._workers: list[LoadWorker] = []
        self._request_id = 0
        self._success_callback = None
        self._loading = False
        self._next_offset = 0
        self._chunk = _FIRST_CHUNK

        self._search_timer = QTimer(self)
        self._search_timer.setSingleShot(True)
        self._search_timer.setInterval(250)
        self._search_timer.timeout.connect(self._apply_search)

        self._build_ui()

        geometry = self._settings.value("geometry")
        if geometry:
            self.restoreGeometry(geometry)

    # ---------- 界面搭建 ----------

    def _build_ui(self) -> None:
        central = QWidget()
        root = QVBoxLayout(central)
        root.setContentsMargins(20, 16, 20, 12)
        root.setSpacing(14)
        self.setCentralWidget(central)

        # 文件栏
        self._file_label = QLabel("未打开文件")
        self._file_label.setObjectName("FileName")
        self._path_label = ElidedLabel()
        self._path_label.setObjectName("Muted")
        self._info_label = QLabel()
        self._info_label.setObjectName("Muted")
        choose_button = QPushButton("选择文件")
        choose_button.setObjectName("PrimaryButton")
        choose_button.clicked.connect(self.choose_file)
        QShortcut(QKeySequence("Ctrl+O"), self).activated.connect(self.choose_file)

        file_column = QVBoxLayout()
        file_column.setSpacing(2)
        file_column.addWidget(self._file_label)
        file_column.addWidget(self._path_label)
        file_column.addWidget(self._info_label)
        file_row = QHBoxLayout()
        file_row.addLayout(file_column, 1)
        file_row.addWidget(choose_button)
        root.addLayout(file_row)

        # 统计卡片
        self._sheet_card = StatCard("Sheet 总数")
        self._row_card = StatCard("数据总行数")
        self._column_card = StatCard("数据总列数")
        cards = QHBoxLayout()
        cards.setSpacing(12)
        for card in (self._sheet_card, self._row_card, self._column_card):
            cards.addWidget(card)
        cards.addStretch(1)
        root.addLayout(cards)

        # 内容区：未打开文件时显示拖放提示，打开后显示页签列表和数据表格
        self._stack = QStackedWidget()
        self._stack.addWidget(self._build_empty_page())
        self._stack.addWidget(self._build_workspace())
        root.addWidget(self._stack, 1)

        # 状态栏
        self._busy_bar = QProgressBar()
        self._busy_bar.setRange(0, 0)
        self._busy_bar.setFixedSize(140, 4)
        self._busy_bar.setTextVisible(False)
        self._busy_bar.hide()
        self.statusBar().addPermanentWidget(self._busy_bar)
        self.statusBar().showMessage("就绪")

    def _build_empty_page(self) -> QWidget:
        page = QWidget()
        page.setObjectName("Card")
        layout = QVBoxLayout(page)
        layout.setAlignment(Qt.AlignmentFlag.AlignCenter)
        layout.setSpacing(10)

        title = QLabel("将 Excel 文件拖到这里")
        title.setObjectName("DropTitle")
        title.setAlignment(Qt.AlignmentFlag.AlignCenter)
        hint = QLabel("支持 .xlsx、.xlsm、.csv 格式，所有处理都在本机完成")
        hint.setObjectName("Muted")
        hint.setAlignment(Qt.AlignmentFlag.AlignCenter)
        button = QPushButton("选择 Excel 文件")
        button.setObjectName("PrimaryButton")
        button.clicked.connect(self.choose_file)

        layout.addStretch(1)
        layout.addWidget(title)
        layout.addWidget(hint)
        layout.addSpacing(10)
        layout.addWidget(button, 0, Qt.AlignmentFlag.AlignHCenter)
        layout.addStretch(1)
        return page

    def _build_workspace(self) -> QWidget:
        self._sheet_list = SheetList()
        self._sheet_list.itemSelectionChanged.connect(self._on_selection_changed)

        self._header_check = QCheckBox("第一行作为表头")
        self._header_check.setChecked(True)
        self._header_check.toggled.connect(self._on_header_toggled)

        self._search_box = SearchBox()
        self._search_box.setPlaceholderText("搜索已加载的行")
        self._search_box.setClearButtonEnabled(True)
        self._search_box.setMinimumWidth(240)
        self._search_box.textChanged.connect(self._search_timer.start)

        self._load_more_button = QPushButton("加载更多")
        self._load_more_button.clicked.connect(self.load_more)

        self._table = DataTableView()
        self._table.verticalScrollBar().valueChanged.connect(self._on_table_scrolled)

        self._footer_label = QLabel()
        self._footer_label.setObjectName("Muted")

        preview = QWidget()
        preview_layout = QVBoxLayout(preview)
        preview_layout.setContentsMargins(0, 0, 0, 0)
        preview_layout.setSpacing(8)
        controls = QHBoxLayout()
        controls.addWidget(self._header_check)
        controls.addStretch(1)
        controls.addWidget(self._search_box)
        controls.addWidget(self._load_more_button)
        preview_layout.addLayout(controls)
        preview_layout.addWidget(self._table, 1)
        preview_layout.addWidget(self._footer_label)

        splitter = QSplitter(Qt.Orientation.Horizontal)
        splitter.addWidget(self._sheet_list)
        splitter.addWidget(preview)
        splitter.setStretchFactor(0, 0)
        splitter.setStretchFactor(1, 1)
        splitter.setSizes([300, 900])
        return splitter

    # ---------- 打开文件 ----------

    @property
    def model(self):
        return self._table.model()

    def choose_file(self) -> None:
        start_dir = self._settings.value("last_dir", "", type=str)
        if not os.path.isdir(start_dir):
            start_dir = os.path.expanduser("~")
        path, _ = QFileDialog.getOpenFileName(self, "选择 Excel 文件", start_dir, _FILE_FILTER)
        if path:
            self.open_path(path)

    def open_path(self, path: str) -> None:
        path = os.path.abspath(path)
        if not is_supported(path):
            QMessageBox.warning(self, "无法打开", "不支持的文件格式，仅支持 .xlsx、.xlsm 和 .csv 文件。")
            return
        self._settings.setValue("last_dir", os.path.dirname(path))

        self._meta = None
        self._current_sheet = None
        self._loading = False
        self.model.reset()
        self._sheet_list.set_sheets([])
        for card in (self._sheet_card, self._row_card, self._column_card):
            card.set_value("—")
        self._search_box.clear()
        self._file_label.setText(os.path.basename(path))
        self._path_label.setText(path)
        self._info_label.setText("")
        self._stack.setCurrentIndex(0)
        self._refresh_footer()

        self._set_busy(True, f"正在读取 {os.path.basename(path)} …")
        self._run(read_workbook_meta, path, on_success=self._on_meta_ready)

    def _on_meta_ready(self, meta: WorkbookMeta) -> None:
        self._set_busy(False)
        self._meta = meta
        self._info_label.setText(
            f"大小 {_human_size(meta.size)}　修改时间 {meta.modified:%Y-%m-%d %H:%M}"
        )
        self._sheet_list.set_sheets(meta.sheets)
        self._update_cards()
        self._stack.setCurrentIndex(1)

        count = len(meta.sheets)
        if count == 0:
            self.statusBar().showMessage("文件中没有任何页签")
            return
        self.statusBar().showMessage(f"已打开 {meta.file_name}，共 {count} 个页签")

        # 默认选中第一个可见的页签
        first = next((s.index for s in meta.sheets if not s.hidden), 0)
        self._sheet_list.selectRow(first)

    def _update_cards(self) -> None:
        sheets = self._meta.sheets if self._meta else []
        self._sheet_card.set_value(f"{len(sheets):,}")
        self._row_card.set_value(f"{sum(s.row_count for s in sheets):,}")
        self._column_card.set_value(f"{sum(s.column_count for s in sheets):,}")

    # ---------- 读取页签数据 ----------

    def _run(self, func, *args, on_success=None) -> None:
        """启动后台读取；发起新请求时，旧请求的结果会被丢弃。"""
        self._request_id += 1
        self._success_callback = on_success
        self._workers = [worker for worker in self._workers if worker.isRunning()]
        for worker in self._workers:
            worker.cancel()
        worker = LoadWorker(self._request_id, func, *args, parent=self)
        worker.succeeded.connect(self._on_worker_succeeded)
        worker.failed.connect(self._on_worker_failed)
        self._workers.append(worker)
        worker.start()

    def _on_worker_succeeded(self, request_id: int, result) -> None:
        if request_id != self._request_id:
            return
        callback, self._success_callback = self._success_callback, None
        if callback:
            callback(result)

    def _on_worker_failed(self, request_id: int, message: str) -> None:
        if request_id != self._request_id:
            return
        self._success_callback = None
        self._loading = False
        self._set_busy(False)
        self.statusBar().showMessage("读取失败")
        QMessageBox.warning(self, "读取失败", message)

    def _set_busy(self, busy: bool, message: str = "") -> None:
        self._busy_bar.setVisible(busy)
        if message:
            self.statusBar().showMessage(message)

    def _on_selection_changed(self) -> None:
        self._on_sheet_selected(self._sheet_list.currentRow())

    def _on_sheet_selected(self, row: int) -> None:
        if self._meta is None or not 0 <= row < len(self._meta.sheets):
            return
        sheet = self._meta.sheets[row]
        if sheet == self._current_sheet and (self._loading or self.model.loaded_count()):
            return
        self._current_sheet = sheet
        self._next_offset = 0
        self._chunk = _FIRST_CHUNK
        self._search_box.clear()
        self.model.reset()
        self._refresh_footer()
        self._request_page(PREVIEW_ROWS)

    def _request_page(self, limit: int) -> None:
        if self._loading or self._meta is None or self._current_sheet is None:
            return
        sheet = self._current_sheet
        self._loading = True
        self._set_busy(True, f"正在读取页签“{sheet.name}” …")
        self._run(read_sheet_page, self._meta.path, sheet, self._next_offset, limit, on_success=self._on_page_ready)

    def _on_page_ready(self, page) -> None:
        self._loading = False
        self._set_busy(False)
        if page.offset == 0:
            self.model.set_page(page)
        else:
            self.model.append_page(page)
        self._next_offset = page.offset + len(page.rows)

        # 实际读到的范围比文件记录的大时，修正页签列表和统计卡片
        sheet = self._current_sheet
        if sheet and (page.total_rows != sheet.row_count or page.total_columns != sheet.column_count):
            updated = SheetInfo(sheet.index, sheet.name, page.total_rows, page.total_columns, sheet.hidden)
            self._meta.sheets[sheet.index] = updated
            self._current_sheet = updated
            self._sheet_list.update_sheet(updated)
            self._update_cards()

        self.statusBar().showMessage(f"页签“{sheet.name}”：已加载 {self.model.loaded_count():,} 行")
        self._refresh_footer()

    def load_more(self) -> None:
        if self._loading or self.model.exhausted:
            return
        chunk = self._chunk
        self._chunk = min(chunk * 2, _MAX_CHUNK)
        self._request_page(chunk)

    def _on_table_scrolled(self, value: int) -> None:
        bar = self._table.verticalScrollBar()
        if value >= bar.maximum() - 1 and not self._loading and not self.model.exhausted:
            self.load_more()

    def _on_header_toggled(self, checked: bool) -> None:
        self.model.set_use_header(checked)
        self._refresh_footer()

    def _apply_search(self) -> None:
        self.model.set_keyword(self._search_box.text())
        self._refresh_footer()

    def _refresh_footer(self) -> None:
        model = self.model
        sheet = self._current_sheet
        if sheet is None:
            self._footer_label.setText("选择左侧页签以查看数据")
            self._load_more_button.setText("加载更多")
            self._load_more_button.setEnabled(False)
            return

        text = f"已加载 {model.loaded_count():,} / {model.total_rows:,} 行，{model.total_columns:,} 列"
        if self._search_box.text().strip():
            text += f"，匹配 {model.rowCount():,} 行"
            if not model.exhausted:
                text += "（搜索只覆盖已加载的行，可继续加载）"
        self._footer_label.setText(text)

        if model.exhausted:
            self._load_more_button.setText("已全部加载")
            self._load_more_button.setEnabled(False)
        else:
            remaining = max(model.total_rows - model.loaded_count(), 0)
            self._load_more_button.setText(f"加载更多（剩余 {remaining:,} 行）")
            self._load_more_button.setEnabled(True)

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
        for worker in self._workers:
            if worker.isRunning():
                worker.cancel()
        for worker in self._workers:
            if worker.isRunning():
                worker.wait(3000)
        super().closeEvent(event)
