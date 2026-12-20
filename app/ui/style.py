"""界面样式：浅色的现代工具软件风格。"""

STYLE_SHEET = """
QWidget {
    font-family: "Microsoft YaHei UI", "Microsoft YaHei", "Segoe UI";
    font-size: 14px;
    color: #1f2937;
}
QMainWindow, QDialog, QMessageBox, QWidget#Content {
    background: #f4f5f7;
}

/* ---------- 侧边栏 ---------- */
QFrame#Sidebar {
    background: #ffffff;
    border-right: 1px solid #e3e6ea;
}
QLabel#BrandName {
    color: #111827;
    font-size: 18px;
    font-weight: 700;
}
QLabel#BrandSub {
    color: #9ca3af;
    font-size: 12px;
}
QLabel#NavSection {
    color: #9ca3af;
    font-size: 12px;
    font-weight: 600;
    padding-left: 8px;
}
QListWidget#NavList {
    background: transparent;
    border: none;
    outline: 0;
}
QListWidget#NavList::item {
    color: #374151;
    padding: 0 12px;
    border-radius: 6px;
}
QListWidget#NavList::item:hover {
    background: #f3f4f6;
}
QListWidget#NavList::item:selected {
    background: #e8f0fe;
    color: #1d4ed8;
    font-weight: 600;
}

/* ---------- 页面文字 ---------- */
QLabel#PageTitle {
    color: #111827;
    font-size: 22px;
    font-weight: 700;
}
QLabel#PageDesc {
    color: #6b7280;
    font-size: 13px;
}
QLabel#FileName {
    color: #111827;
    font-size: 16px;
    font-weight: 600;
}
QLabel#Muted {
    color: #6b7280;
}
QLabel#MutedSmall {
    color: #9ca3af;
    font-size: 12px;
}
QLabel#DropTitle {
    color: #374151;
    font-size: 22px;
    font-weight: 600;
}
QLabel#PanelTitle {
    color: #111827;
    font-size: 15px;
    font-weight: 600;
}
QLabel#PanelSub {
    color: #6b7280;
    font-size: 13px;
}
QLabel#RowLabel {
    color: #374151;
    font-size: 13px;
    font-weight: 600;
}
QLabel#TileValue {
    color: #111827;
    font-size: 21px;
    font-weight: 700;
}
QLabel#TileValue[tone="ok"] {
    color: #15803d;
}
QLabel#TileValue[tone="danger"] {
    color: #dc2626;
}
QLabel#TileValue[tone="warn"] {
    color: #b45309;
}
QLabel#TileTitle {
    color: #6b7280;
    font-size: 12px;
}
QLabel#MappingStatus {
    color: #6b7280;
    font-size: 12px;
}
QLabel#MappingStatus[state="ok"] {
    color: #15803d;
}
QLabel#MappingStatus[state="warn"] {
    color: #b45309;
    font-weight: 600;
}

/* ---------- 卡片 ---------- */
QFrame#Card {
    background: #ffffff;
    border: 1px solid #e3e6ea;
    border-radius: 8px;
}

/* ---------- 按钮 ---------- */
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
QPushButton#SmallButton {
    padding: 3px 12px;
    font-size: 13px;
}

/* ---------- 输入控件 ---------- */
QComboBox, QLineEdit {
    background: #ffffff;
    border: 1px solid #d1d5db;
    border-radius: 6px;
    padding: 5px 10px;
    min-height: 20px;
    selection-background-color: #2f6fed;
    selection-color: #ffffff;
}
QComboBox:hover, QLineEdit:hover {
    border-color: #9ca3af;
}
QComboBox:focus, QLineEdit:focus {
    border-color: #2f6fed;
}
QComboBox:disabled, QLineEdit:disabled {
    color: #9ca3af;
    background: #f9fafb;
    border-color: #e5e7eb;
}
QComboBox[missing="true"] {
    border-color: #dc2626;
    background: #fff8f8;
}
QComboBox QAbstractItemView {
    background: #ffffff;
    border: 1px solid #d1d5db;
    selection-background-color: #e8f0fe;
    selection-color: #1d4ed8;
    outline: 0;
}

/* ---------- 页签 ---------- */
QTabWidget::pane {
    border: none;
    background: transparent;
    border-top: 1px solid #eef0f3;
}
QTabBar::tab {
    background: transparent;
    color: #6b7280;
    padding: 7px 14px;
    border: none;
    border-bottom: 2px solid transparent;
}
QTabBar::tab:selected {
    color: #1d4ed8;
    border-bottom: 2px solid #2f6fed;
    font-weight: 600;
}
QTabBar::tab:hover {
    color: #1f2937;
}

/* ---------- 表格 ---------- */
QTableView {
    background: #ffffff;
    border: 1px solid #e3e6ea;
    border-radius: 8px;
    gridline-color: #eef0f3;
    alternate-background-color: #f8f9fb;
    selection-background-color: #dce7fd;
    selection-color: #111827;
    outline: 0;
}
QTableView::item {
    padding: 0 8px;
    border: none;
}
QHeaderView::section {
    background: #f3f4f6;
    color: #4b5563;
    border: none;
    border-right: 1px solid #e5e7eb;
    border-bottom: 1px solid #e3e6ea;
    padding: 7px 8px;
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
QTableView#ResultTable {
    font-size: 13px;
}
QTableView#ResultTable QHeaderView::section {
    font-size: 13px;
    padding: 6px 8px;
}

QSplitter::handle {
    background: transparent;
}
QSplitter::handle:horizontal {
    width: 12px;
}

/* ---------- 滚动条 ---------- */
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

/* ---------- 状态栏 ---------- */
QStatusBar {
    background: #ffffff;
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
