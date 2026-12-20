"""页签列表：显示每个 sheet 的名称、行数和列数。"""

from __future__ import annotations

from PySide6.QtCore import Qt
from PySide6.QtGui import QColor
from PySide6.QtWidgets import QAbstractItemView, QHeaderView, QTableWidget, QTableWidgetItem

from app.services.excel_reader import SheetInfo


class SheetList(QTableWidget):
    def __init__(self, parent=None):
        super().__init__(0, 3, parent)
        self.setHorizontalHeaderLabels(["页签", "行数", "列数"])
        self.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self.setSelectionMode(QAbstractItemView.SelectionMode.SingleSelection)
        self.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.setSortingEnabled(False)
        self.setAlternatingRowColors(True)
        self.setShowGrid(False)
        self.verticalHeader().setVisible(False)
        self.verticalHeader().setDefaultSectionSize(32)
        self.setMinimumWidth(280)

        header = self.horizontalHeader()
        header.setSectionResizeMode(0, QHeaderView.ResizeMode.Stretch)
        header.setSectionResizeMode(1, QHeaderView.ResizeMode.ResizeToContents)
        header.setSectionResizeMode(2, QHeaderView.ResizeMode.ResizeToContents)
        header.setStretchLastSection(False)

    def set_sheets(self, sheets: list[SheetInfo]) -> None:
        self.blockSignals(True)
        self.clearContents()
        self.setRowCount(len(sheets))
        for sheet in sheets:
            self._fill_row(sheet)
        self.blockSignals(False)

    def update_sheet(self, sheet: SheetInfo) -> None:
        if 0 <= sheet.index < self.rowCount():
            self._fill_row(sheet)

    def _fill_row(self, sheet: SheetInfo) -> None:
        muted = QColor("#9ca3af")

        name = QTableWidgetItem(f"{sheet.name}（隐藏）" if sheet.hidden else sheet.name)
        name.setToolTip("\n".join(filter(None, [
            sheet.name,
            "隐藏页签" if sheet.hidden else "",
            f"数据行数 {sheet.row_count:,}",
            f"数据列数 {sheet.column_count:,}",
        ])))
        if sheet.hidden:
            name.setForeground(muted)

        rows = QTableWidgetItem(f"{sheet.row_count:,}")
        columns = QTableWidgetItem(f"{sheet.column_count:,}")
        for item in (rows, columns):
            item.setTextAlignment(Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter)
            if sheet.hidden:
                item.setForeground(muted)

        for column, item in enumerate((name, rows, columns)):
            self.setItem(sheet.index, column, item)
