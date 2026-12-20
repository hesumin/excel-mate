"""核对结果在界面表格中展示用的数据模型。"""

from __future__ import annotations

from PySide6.QtCore import QAbstractTableModel, QModelIndex, Qt
from PySide6.QtGui import QColor, QFont
from PySide6.QtWidgets import QApplication

from app.services.isrp_reconcile import (
    RESULT_HEADERS,
    STATUS_AMOUNT_DIFF,
    STATUS_MATCHED,
    STATUS_ONLY_MID,
    STATUS_ONLY_SALES,
    ReconcileRow,
)

_STATUS_COLORS = {
    STATUS_MATCHED: QColor("#15803d"),
    STATUS_AMOUNT_DIFF: QColor("#b91c1c"),
    STATUS_ONLY_SALES: QColor("#b45309"),
    STATUS_ONLY_MID: QColor("#b45309"),
}
_MUTED = QColor("#6b7280")
_RIGHT = Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter
_LEFT = Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter
_CENTER = Qt.AlignmentFlag.AlignCenter


class ReconcileResultModel(QAbstractTableModel):
    def __init__(self, parent=None):
        super().__init__(parent)
        self._rows: list[ReconcileRow] = []
        self._bold_font = QFont(QApplication.font())
        self._bold_font.setBold(True)

    def set_rows(self, rows: list[ReconcileRow]) -> None:
        self.beginResetModel()
        self._rows = list(rows)
        self.endResetModel()

    def rows(self) -> list[ReconcileRow]:
        return self._rows

    def rowCount(self, parent=QModelIndex()) -> int:
        return 0 if parent.isValid() else len(self._rows)

    def columnCount(self, parent=QModelIndex()) -> int:
        return 0 if parent.isValid() else len(RESULT_HEADERS)

    def data(self, index: QModelIndex, role: int = Qt.ItemDataRole.DisplayRole):
        if not index.isValid():
            return None
        row = self._rows[index.row()]
        column = index.column()

        if role == Qt.ItemDataRole.DisplayRole:
            if column == 0:
                return row.doc_no
            if column == 1:
                return row.customer_code
            if column == 2:
                return row.project
            if column == 3:
                return f"{row.sales_amount:,.2f}"
            if column == 4:
                return f"{row.mid_amount:,.2f}"
            if column == 5:
                return f"{row.difference:,.2f}"
            if column == 6:
                return row.status
            if column == 7:
                return f"{row.sales_count:,}"
            if column == 8:
                return f"{row.mid_count:,}"
            return None

        if role == Qt.ItemDataRole.TextAlignmentRole:
            if column in (3, 4, 5, 7, 8):
                return _RIGHT
            if column == 6:
                return _CENTER
            return _LEFT

        if role == Qt.ItemDataRole.ForegroundRole:
            if column == 6:
                return _STATUS_COLORS.get(row.status)
            if column == 5 and row.difference != 0:
                return _STATUS_COLORS[STATUS_AMOUNT_DIFF]
            if column in (7, 8):
                return _MUTED
            return None

        if role == Qt.ItemDataRole.FontRole and (column == 6 or (column == 5 and row.difference != 0)):
            return self._bold_font
        return None

    def headerData(self, section: int, orientation: Qt.Orientation, role: int = Qt.ItemDataRole.DisplayRole):
        if role != Qt.ItemDataRole.DisplayRole:
            return None
        if orientation == Qt.Orientation.Horizontal:
            return RESULT_HEADERS[section] if 0 <= section < len(RESULT_HEADERS) else None
        return str(section + 1)
