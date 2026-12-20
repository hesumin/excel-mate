"""表格结构：展示表格名、全部页签，以及每个页签包含的字段。"""

from __future__ import annotations

import os

from PySide6.QtCore import QSettings, Qt
from PySide6.QtGui import QColor
from PySide6.QtWidgets import (
    QAbstractItemView,
    QFileDialog,
    QFrame,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QMessageBox,
    QPushButton,
    QSplitter,
    QStackedWidget,
    QTableWidget,
    QTableWidgetItem,
    QVBoxLayout,
    QWidget,
)

from app import APP_NAME
from app.features.base import FeaturePage
from app.services.excel_reader import (
    Field,
    SheetStructure,
    WorkbookStructure,
    is_supported,
    read_workbook_structure,
)
from app.ui.widgets import ElidedLabel
from app.workers.load_worker import LoadWorker

_FILE_FILTER = "Excel 文件 (*.xlsx *.xlsm *.csv);;所有文件 (*)"
_MUTED = QColor("#9ca3af")
_SECONDARY = QColor("#4b5563")


def _human_size(size: int) -> str:
    value = float(size)
    for unit in ("B", "KB", "MB", "GB"):
        if value < 1024 or unit == "GB":
            return f"{value:.0f} {unit}" if unit == "B" else f"{value:.1f} {unit}"
        value /= 1024
    return f"{size} B"


def _configure_table(table: QTableWidget) -> None:
    table.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
    table.setSelectionMode(QAbstractItemView.SelectionMode.SingleSelection)
    table.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
    table.setSortingEnabled(False)
    table.setAlternatingRowColors(True)
    table.setShowGrid(False)
    table.verticalHeader().setVisible(False)
    table.verticalHeader().setDefaultSectionSize(36)


class StructurePage(FeaturePage):
    def __init__(self, parent=None):
        super().__init__(parent)
        self._settings = QSettings(APP_NAME, APP_NAME)
        self._structure: WorkbookStructure | None = None
        self._workers: list[LoadWorker] = []
        self._request_id = 0
        self._success_callback = None
        self._build_ui()

    # ---------- 界面搭建 ----------

    def _build_ui(self) -> None:
        root = QVBoxLayout(self)
        root.setContentsMargins(0, 0, 0, 0)
        root.setSpacing(16)

        title = QLabel("表格结构")
        title.setObjectName("PageTitle")
        description = QLabel("查看表格名称、包含的页签，以及每个页签的字段")
        description.setObjectName("PageDesc")
        header = QVBoxLayout()
        header.setSpacing(4)
        header.addWidget(title)
        header.addWidget(description)
        root.addLayout(header)

        root.addWidget(self._build_file_card())

        self._body_stack = QStackedWidget()
        self._body_stack.addWidget(self._build_empty_page())
        self._body_stack.addWidget(self._build_result_page())
        self._body_stack.setCurrentIndex(0)
        root.addWidget(self._body_stack, 1)

    def _build_file_card(self) -> QFrame:
        card = QFrame()
        card.setObjectName("Card")
        layout = QHBoxLayout(card)
        layout.setContentsMargins(18, 14, 18, 14)
        layout.setSpacing(16)

        text_column = QVBoxLayout()
        text_column.setSpacing(3)
        self._file_label = QLabel("未选择文件")
        self._file_label.setObjectName("FileName")
        self._path_label = ElidedLabel("选择表格后，这里会显示文件路径")
        self._path_label.setObjectName("Muted")
        self._meta_label = QLabel("")
        self._meta_label.setObjectName("MutedSmall")
        text_column.addWidget(self._file_label)
        text_column.addWidget(self._path_label)
        text_column.addWidget(self._meta_label)

        self._choose_button = QPushButton("选择文件")
        self._choose_button.setObjectName("PrimaryButton")
        self._choose_button.clicked.connect(self.choose_file)

        layout.addLayout(text_column, 1)
        layout.addWidget(self._choose_button, 0, Qt.AlignmentFlag.AlignVCenter)
        return card

    def _build_empty_page(self) -> QWidget:
        page = QFrame()
        page.setObjectName("Card")
        layout = QVBoxLayout(page)
        layout.setAlignment(Qt.AlignmentFlag.AlignCenter)
        layout.setSpacing(8)

        title = QLabel("把 Excel 文件拖到这里")
        title.setObjectName("DropTitle")
        title.setAlignment(Qt.AlignmentFlag.AlignCenter)
        hint = QLabel("支持 .xlsx、.xlsm、.csv 格式 · 所有处理都在本机完成")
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

    def _build_result_page(self) -> QWidget:
        # 左侧：页签列表
        self._sheet_count_label = QLabel("")
        self._sheet_count_label.setObjectName("MutedSmall")
        sheet_header = QHBoxLayout()
        sheet_title = QLabel("页签")
        sheet_title.setObjectName("PanelTitle")
        sheet_header.addWidget(sheet_title)
        sheet_header.addStretch(1)
        sheet_header.addWidget(self._sheet_count_label)
        sheet_header.setContentsMargins(2, 0, 4, 0)

        self._sheet_table = QTableWidget(0, 2)
        self._sheet_table.setHorizontalHeaderLabels(["页签", "字段数"])
        _configure_table(self._sheet_table)
        self._sheet_table.setMinimumWidth(260)
        sheet_table_header = self._sheet_table.horizontalHeader()
        sheet_table_header.setSectionResizeMode(0, QHeaderView.ResizeMode.Stretch)
        sheet_table_header.setSectionResizeMode(1, QHeaderView.ResizeMode.ResizeToContents)
        sheet_table_header.setStretchLastSection(False)
        self._sheet_table.itemSelectionChanged.connect(self._on_sheet_selection_changed)

        sheet_panel = QWidget()
        sheet_layout = QVBoxLayout(sheet_panel)
        sheet_layout.setContentsMargins(0, 0, 0, 0)
        sheet_layout.setSpacing(8)
        sheet_layout.addLayout(sheet_header)
        sheet_layout.addWidget(self._sheet_table, 1)

        # 右侧：字段列表
        self._fields_title = QLabel("选择左侧页签查看字段")
        self._fields_title.setObjectName("PanelSub")
        fields_header = QHBoxLayout()
        fields_title = QLabel("字段")
        fields_title.setObjectName("PanelTitle")
        fields_header.addWidget(fields_title)
        fields_header.addSpacing(8)
        fields_header.addWidget(self._fields_title)
        fields_header.addStretch(1)
        fields_header.setContentsMargins(2, 0, 4, 0)

        self._field_table = QTableWidget(0, 3)
        self._field_table.setHorizontalHeaderLabels(["序号", "列", "字段名"])
        _configure_table(self._field_table)
        self._field_table.verticalHeader().setDefaultSectionSize(34)
        field_table_header = self._field_table.horizontalHeader()
        field_table_header.setSectionResizeMode(0, QHeaderView.ResizeMode.ResizeToContents)
        field_table_header.setSectionResizeMode(1, QHeaderView.ResizeMode.ResizeToContents)
        field_table_header.setSectionResizeMode(2, QHeaderView.ResizeMode.Stretch)
        field_table_header.setStretchLastSection(False)

        hint = QLabel("字段取自页签第 1 行表头，空表头显示为“（未命名）”")
        hint.setObjectName("MutedSmall")

        fields_panel = QWidget()
        fields_layout = QVBoxLayout(fields_panel)
        fields_layout.setContentsMargins(0, 0, 0, 0)
        fields_layout.setSpacing(8)
        fields_layout.addLayout(fields_header)
        fields_layout.addWidget(self._field_table, 1)
        fields_layout.addWidget(hint)

        splitter = QSplitter(Qt.Orientation.Horizontal)
        splitter.addWidget(sheet_panel)
        splitter.addWidget(fields_panel)
        splitter.setStretchFactor(0, 0)
        splitter.setStretchFactor(1, 1)
        splitter.setSizes([320, 860])
        splitter.setChildrenCollapsible(False)

        page = QWidget()
        layout = QVBoxLayout(page)
        layout.setContentsMargins(0, 0, 0, 0)
        layout.addWidget(splitter)
        return page

    # ---------- 打开文件 ----------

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

        self._reset_view()
        self.busy_changed.emit(True, f"正在读取 {os.path.basename(path)} …")
        self._run(read_workbook_structure, path, on_success=self._on_structure_ready)

    def _reset_view(self) -> None:
        self._structure = None
        self._file_label.setText("未选择文件")
        self._path_label.setText("选择表格后，这里会显示文件路径")
        self._meta_label.setText("")
        self._choose_button.setText("选择文件")

        self._sheet_table.blockSignals(True)
        self._sheet_table.clearContents()
        self._sheet_table.setRowCount(0)
        self._sheet_table.blockSignals(False)
        self._field_table.setRowCount(0)
        self._sheet_count_label.setText("")
        self._fields_title.setText("选择左侧页签查看字段")
        self._body_stack.setCurrentIndex(0)

    def _on_structure_ready(self, structure: WorkbookStructure) -> None:
        self.busy_changed.emit(False, "")
        self._structure = structure

        self._file_label.setText(structure.file_name)
        self._path_label.setText(structure.path)
        self._meta_label.setText(
            f"大小 {_human_size(structure.size)} · 修改时间 {structure.modified:%Y-%m-%d %H:%M}"
            f" · 共 {len(structure.sheets)} 个页签"
        )
        self._choose_button.setText("更换文件")
        self._sheet_count_label.setText(f"共 {len(structure.sheets)} 个")

        sheets = structure.sheets
        self._sheet_table.blockSignals(True)
        self._sheet_table.clearContents()
        self._sheet_table.setRowCount(len(sheets))
        for sheet in sheets:
            self._fill_sheet_row(sheet)
        first = next((s.index for s in sheets if not s.hidden), 0)
        if sheets:
            self._sheet_table.selectRow(first)
        self._sheet_table.blockSignals(False)

        if not sheets:
            self.status_message.emit("表格中没有任何页签")
            return
        self._on_sheet_selection_changed()
        self._body_stack.setCurrentIndex(1)
        self.status_message.emit(f"已读取 {structure.file_name}：{len(sheets)} 个页签")

    def _fill_sheet_row(self, sheet: SheetStructure) -> None:
        name = QTableWidgetItem(f"{sheet.name}（隐藏）" if sheet.hidden else sheet.name)
        name.setToolTip("\n".join(filter(None, [
            sheet.name,
            "隐藏页签" if sheet.hidden else "",
            f"{sheet.field_count} 个字段",
        ])))
        if sheet.hidden:
            name.setForeground(_MUTED)

        count = QTableWidgetItem(f"{sheet.field_count}")
        count.setTextAlignment(Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter)
        count.setForeground(_SECONDARY if not sheet.hidden else _MUTED)

        self._sheet_table.setItem(sheet.index, 0, name)
        self._sheet_table.setItem(sheet.index, 1, count)

    # ---------- 字段展示 ----------

    def _on_sheet_selection_changed(self) -> None:
        row = self._sheet_table.currentRow()
        if self._structure is None or not 0 <= row < len(self._structure.sheets):
            return
        sheet = self._structure.sheets[row]
        suffix = "（隐藏页签）" if sheet.hidden else ""
        self._fields_title.setText(f"{sheet.name}{suffix} · 共 {sheet.field_count} 个字段")
        self._fill_fields(sheet)

    def _fill_fields(self, sheet: SheetStructure) -> None:
        fields = sheet.fields
        self._field_table.setRowCount(len(fields))
        for row, field in enumerate(fields):
            self._field_table.setItem(row, 0, self._index_item(row))
            self._field_table.setItem(row, 1, self._letter_item(field))
            self._field_table.setItem(row, 2, self._name_item(field))

    @staticmethod
    def _index_item(row: int) -> QTableWidgetItem:
        item = QTableWidgetItem(str(row + 1))
        item.setTextAlignment(Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter)
        item.setForeground(_MUTED)
        return item

    @staticmethod
    def _letter_item(field: Field) -> QTableWidgetItem:
        item = QTableWidgetItem(field.letter)
        item.setTextAlignment(Qt.AlignmentFlag.AlignCenter | Qt.AlignmentFlag.AlignVCenter)
        item.setForeground(_MUTED)
        return item

    @staticmethod
    def _name_item(field: Field) -> QTableWidgetItem:
        if field.name:
            item = QTableWidgetItem(field.name)
            item.setToolTip(f"列 {field.letter}：{field.name}")
            return item
        item = QTableWidgetItem("（未命名）")
        item.setForeground(_MUTED)
        font = item.font()
        font.setItalic(True)
        item.setFont(font)
        item.setToolTip(f"列 {field.letter}：表头为空")
        return item

    # ---------- 后台读取 ----------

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
        self.busy_changed.emit(False, "")
        self.status_message.emit("读取失败")
        QMessageBox.warning(self, "读取失败", message)

    def shutdown(self) -> None:
        for worker in self._workers:
            if worker.isRunning():
                worker.cancel()
        for worker in self._workers:
            if worker.isRunning():
                worker.wait(3000)
