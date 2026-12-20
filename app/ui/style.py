"""界面样式：浅色的现代工具软件风格。"""

STYLE_SHEET = """
QWidget {
    font-family: "Microsoft YaHei UI", "Microsoft YaHei", "Segoe UI";
    font-size: 14px;
    color: #1f2937;
}
QMainWindow, QDialog, QMessageBox {
    background: #f4f5f7;
}

QFrame#Card {
    background: #ffffff;
    border: 1px solid #e3e6ea;
    border-radius: 8px;
}
QLabel#CardTitle {
    color: #6b7280;
    font-size: 13px;
}
QLabel#CardValue {
    color: #111827;
    font-size: 26px;
    font-weight: 600;
}

QLabel#FileName {
    color: #111827;
    font-size: 17px;
    font-weight: 600;
}
QLabel#Muted {
    color: #6b7280;
}
QLabel#DropTitle {
    color: #374151;
    font-size: 24px;
    font-weight: 600;
}

QPushButton {
    background: #ffffff;
    border: 1px solid #d1d5db;
    border-radius: 6px;
    padding: 6px 16px;
}
QPushButton:hover {
    background: #f3f4f6;
    border-color: #9ca3af;
}
QPushButton:pressed {
    background: #e5e7eb;
}
QPushButton:disabled {
    color: #9ca3af;
    background: #f9fafb;
    border-color: #e5e7eb;
}
QPushButton#PrimaryButton {
    background: #2f6fed;
    border: 1px solid #2f6fed;
    color: #ffffff;
    padding: 7px 20px;
    font-weight: 600;
}
QPushButton#PrimaryButton:hover {
    background: #2559c9;
    border-color: #2559c9;
}
QPushButton#PrimaryButton:pressed {
    background: #1e4bb0;
}
QPushButton#PrimaryButton:disabled {
    background: #a9c2f5;
    border-color: #a9c2f5;
}

QLineEdit {
    background: #ffffff;
    border: 1px solid #d1d5db;
    border-radius: 6px;
    padding: 5px 10px;
    selection-background-color: #2f6fed;
}
QLineEdit:focus {
    border: 1px solid #2f6fed;
}
QCheckBox {
    spacing: 6px;
}

QTableView {
    background: #ffffff;
    border: 1px solid #e3e6ea;
    border-radius: 8px;
    gridline-color: #eef0f3;
    alternate-background-color: #f8f9fb;
    selection-background-color: #dce7fd;
    selection-color: #111827;
}
QTableView::item {
    padding: 0 6px;
    border: none;
}
QHeaderView::section {
    background: #f3f4f6;
    color: #4b5563;
    border: none;
    border-right: 1px solid #e5e7eb;
    border-bottom: 1px solid #e3e6ea;
    padding: 6px 8px;
    font-weight: 600;
}
QHeaderView::section:hover {
    background: #e9ebef;
}
QTableCornerButton::section {
    background: #f3f4f6;
    border: none;
    border-bottom: 1px solid #e3e6ea;
}

QSplitter::handle {
    background: transparent;
}
QSplitter::handle:horizontal {
    width: 10px;
}

QScrollBar:vertical {
    background: transparent;
    width: 10px;
    margin: 2px;
}
QScrollBar::handle:vertical {
    background: #c9ced6;
    border-radius: 4px;
    min-height: 30px;
}
QScrollBar::handle:vertical:hover {
    background: #aab1bd;
}
QScrollBar:horizontal {
    background: transparent;
    height: 10px;
    margin: 2px;
}
QScrollBar::handle:horizontal {
    background: #c9ced6;
    border-radius: 4px;
    min-width: 30px;
}
QScrollBar::handle:horizontal:hover {
    background: #aab1bd;
}
QScrollBar::add-line, QScrollBar::sub-line, QScrollBar::add-page, QScrollBar::sub-page {
    background: none;
    border: none;
    height: 0;
    width: 0;
}

QStatusBar {
    color: #6b7280;
    border-top: 1px solid #e3e6ea;
}
QStatusBar::item {
    border: none;
}
QProgressBar {
    border: none;
    background: transparent;
}
QProgressBar::chunk {
    background: #2f6fed;
}

QToolTip {
    background: #ffffff;
    color: #1f2937;
    border: 1px solid #d1d5db;
    padding: 4px 8px;
}
"""
