"""数据表格：按需把已加载的行交给界面显示，几万行也不会卡。"""

from __future__ import annotations

from datetime import date, datetime, time, timedelta

from PySide6.QtCore import QAbstractTableModel, QModelIndex, Qt
from PySide6.QtGui import QKeySequence, QShortcut
from PySide6.QtWidgets import QAbstractItemView, QApplication, QHeaderView, QTableView

from app.services.excel_reader import SheetPage, format_value, sort_key

_FIT_ROW_LIMIT = 2000


def column_letter(number: int) -> str:
    """1 -> A, 27 -> AA"""
    letters = ""
    while number > 0:
        number, remainder = divmod(number - 1, 26)
        letters = chr(65 + remainder) + letters
    return letters


def _is_number_like(value) -> bool:
    return isinstance(value, (int, float, date, datetime, time, timedelta)) and not isinstance(value, bool)


class DataTableModel(QAbstractTableModel):
    """保存已加载的全部行，根据表头开关、搜索关键字和排序条件决定显示哪些行。"""

    def __init__(self, parent=None):
        super().__init__(parent)
        self._rows: list[list] = []
        self._view: list[int] = []
        self._use_header = True
        self._keyword = ""
        self._sort_column = -1
        self._sort_descending = False
        self._columns = 0
        self.total_rows = 0
        self.total_columns = 0
        self.exhausted = True

    # ---------- 数据来源 ----------

    def reset(self) -> None:
        self.beginResetModel()
        self._rows = []
        self._view = []
        self._columns = 0
        self.total_rows = 0
        self.total_columns = 0
        self.exhausted = True
        self.endResetModel()

    def set_page(self, page: SheetPage) -> None:
        self.beginResetModel()
        self._rows = [list(row) for row in page.rows]
        self._apply_totals(page)
        self._rebuild()
        self.endResetModel()

    def append_page(self, page: SheetPage) -> None:
        if not self._rows:
            self.set_page(page)
            return
        self.beginResetModel()
        self._rows.extend(list(row) for row in page.rows)
        self._apply_totals(page)
        self._rebuild()
        self.endResetModel()

    def _apply_totals(self, page: SheetPage) -> None:
        self.total_rows = page.total_rows
        self.total_columns = page.total_columns
        self.exhausted = page.exhausted
        self._columns = max(self.total_columns, max((len(row) for row in self._rows), default=0))

    # ---------- 显示设置 ----------

    def set_use_header(self, enabled: bool) -> None:
        if enabled == self._use_header:
            return
        self._use_header = enabled
        self._refresh()

    def set_keyword(self, keyword: str) -> None:
        keyword = keyword.strip().casefold()
        if keyword == self._keyword:
            return
        self._keyword = keyword
        self._refresh()

    def sort(self, column: int, order=Qt.SortOrder.AscendingOrder) -> None:
        descending = order == Qt.SortOrder.DescendingOrder
        if column == self._sort_column and descending == self._sort_descending:
            return
        self._sort_column = column
        self._sort_descending = descending
        self._refresh()

    # ---------- 内部 ----------

    def _refresh(self) -> None:
        self.beginResetModel()
        self._rebuild()
        self.endResetModel()

    def _rebuild(self) -> None:
        start = 1 if self._use_header and self._rows else 0
        indexes = list(range(start, len(self._rows)))

        if self._keyword:
            keyword = self._keyword
            indexes = [
                index
                for index in indexes
                if any(keyword in format_value(value).casefold() for value in self._rows[index])
            ]

        if 0 <= self._sort_column < self._columns:
            column = self._sort_column

            def key(index: int):
                row = self._rows[index]
                return sort_key(row[column] if column < len(row) else None)

            indexes.sort(key=key, reverse=self._sort_descending)

        self._view = indexes

    def _header_text(self, section: int) -> str:
        if self._use_header and self._rows:
            first = self._rows[0]
            if section < len(first):
                text = format_value(first[section]).replace("\n", " ").strip()
                if text:
                    return text
            return f"列{section + 1}"
        return column_letter(section + 1)

    # ---------- 统计 ----------

    def loaded_count(self) -> int:
        """已加载的行数（包含作为表头的第一行）。"""
        return len(self._rows)

    def header_offset(self) -> int:
        return 1 if self._use_header and self._rows else 0

    # ---------- QAbstractTableModel ----------

    def rowCount(self, parent=QModelIndex()) -> int:
        return 0 if parent.isValid() else len(self._view)

    def columnCount(self, parent=QModelIndex()) -> int:
        return 0 if parent.isValid() else self._columns

    def data(self, index: QModelIndex, role: int = Qt.ItemDataRole.DisplayRole):
        if not index.isValid():
            return None
        row = self._rows[self._view[index.row()]]
        value = row[index.column()] if index.column() < len(row) else None

        if role == Qt.ItemDataRole.DisplayRole:
            return format_value(value)
        if role == Qt.ItemDataRole.UserRole:
            return value
        if role == Qt.ItemDataRole.TextAlignmentRole:
            flag = Qt.AlignmentFlag.AlignRight if _is_number_like(value) else Qt.AlignmentFlag.AlignLeft
            return flag | Qt.AlignmentFlag.AlignVCenter
        return None

    def headerData(self, section: int, orientation: Qt.Orientation, role: int = Qt.ItemDataRole.DisplayRole):
        if role != Qt.ItemDataRole.DisplayRole:
            return None
        if orientation == Qt.Orientation.Vertical:
            return str(section + 1)
        if section >= self._columns:
            return None
        return self._header_text(section)


class DataTableView(QTableView):
    """显示数据模型的表格视图：点击列头排序，Ctrl+C 复制选中内容。"""

    def __init__(self, parent=None):
        super().__init__(parent)
        self._model = DataTableModel(self)
        self.setModel(self._model)
        self.setAlternatingRowColors(True)
        self.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self.setSelectionMode(QAbstractItemView.SelectionMode.ExtendedSelection)
        self.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.setWordWrap(False)
        self.setTextElideMode(Qt.TextElideMode.ElideRight)
        self.setSortingEnabled(True)

        horizontal = self.horizontalHeader()
        horizontal.setMinimumSectionSize(56)
        horizontal.setMaximumSectionSize(420)
        horizontal.setSortIndicator(-1, Qt.SortOrder.AscendingOrder)
        self.verticalHeader().setDefaultSectionSize(28)

        self._model.modelReset.connect(self._auto_fit_columns)
        copy_shortcut = QShortcut(QKeySequence(QKeySequence.StandardKey.Copy), self)
        copy_shortcut.activated.connect(self.copy_selection)

    def model(self) -> DataTableModel:
        return self._model

    def _auto_fit_columns(self) -> None:
        if self._model.rowCount() <= _FIT_ROW_LIMIT:
            self.resizeColumnsToContents()

    def copy_selection(self) -> None:
        selection = self.selectionModel()
        if selection is None:
            return
        cells: dict[int, list[int]] = {}
        for index in selection.selectedIndexes():
            cells.setdefault(index.row(), []).append(index.column())
        lines = []
        for row, columns in sorted(cells.items()):
            values = [self._model.index(row, column).data(Qt.ItemDataRole.DisplayRole) or "" for column in sorted(columns)]
            lines.append("\t".join(values))
        if lines:
            QApplication.clipboard().setText("\n".join(lines))
