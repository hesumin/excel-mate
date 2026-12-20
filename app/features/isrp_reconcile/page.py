"""ISRP 收入核对功能页：选择三张表、调整字段对应、执行核对并保存到新页签。"""

from __future__ import annotations

import os
from dataclasses import dataclass, field
from datetime import datetime

from PySide6.QtCore import QSettings, Qt
from PySide6.QtWidgets import (
    QAbstractItemView,
    QComboBox,
    QFileDialog,
    QFrame,
    QGridLayout,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QLineEdit,
    QMessageBox,
    QPushButton,
    QSizePolicy,
    QStackedWidget,
    QTableView,
    QTabWidget,
    QVBoxLayout,
    QWidget,
)

from app import APP_NAME
from app.features.base import FeaturePage
from app.features.isrp_reconcile.model import ReconcileResultModel
from app.services.errors import UserFacingError
from app.services.excel_reader import (
    SheetStructure,
    WorkbookStructure,
    is_supported,
    read_workbook_structure,
)
from app.services.excel_writer import SaveOutcome, save_reconcile_result, validate_sheet_name
from app.services.isrp_reconcile import (
    DATA_SOURCE,
    DOC_TYPES,
    IC_VALUE,
    PARTICIPATE,
    PUSH_STATUS,
    STATUS_AMOUNT_DIFF,
    STATUS_MATCHED,
    STATUS_ONLY_MID,
    STATUS_ONLY_SALES,
    ReconcileResult,
    SourceTable,
    auto_map_fields,
    reconcile_isrp,
    specs_for,
)
from app.ui.widgets import ElidedLabel
from app.workers.load_worker import LoadWorker

_SOURCE_FILTER = "Excel 文件 (*.xlsx *.xlsm *.csv);;所有文件 (*)"
_TARGET_FILTER = "Excel 工作簿 (*.xlsx *.xlsm)"
_SIDES = ("sales", "mid")
_SIDE_TITLES = {"sales": "销售明细", "mid": "中台上游收入"}
_TABLE_WIDTHS = (106, 88, 118, 124, 124, 96, 106, 88, 80)


def _repolish(widget) -> None:
    style = widget.style()
    style.unpolish(widget)
    style.polish(widget)


def _human_rows(count: int) -> str:
    return f"{count:,}"


@dataclass
class _SourceState:
    path: str = ""
    structure: WorkbookStructure | None = None
    sheet_index: int = -1
    mappings: dict[str, int | None] = field(default_factory=dict)


class StatTile(QFrame):
    """结果摘要里的小统计块。"""

    def __init__(self, title: str, parent=None):
        super().__init__(parent)
        self.setObjectName("Card")
        layout = QVBoxLayout(self)
        layout.setContentsMargins(14, 7, 14, 7)
        layout.setSpacing(0)
        self._value = QLabel("0")
        self._value.setObjectName("TileValue")
        self._title = QLabel(title)
        self._title.setObjectName("TileTitle")
        layout.addWidget(self._value)
        layout.addWidget(self._title)

    def set_value(self, text: str, tone: str = "default") -> None:
        self._value.setText(text)
        self._value.setProperty("tone", tone)
        _repolish(self._value)


class IsrpReconcilePage(FeaturePage):
    def __init__(self, parent=None):
        super().__init__(parent)
        self._settings = QSettings(APP_NAME, APP_NAME)
        self._sources: dict[str, _SourceState] = {side: _SourceState() for side in _SIDES}
        self._mapping_combos: dict[str, dict[str, QComboBox]] = {side: {} for side in _SIDES}
        self._target_path = ""
        self._result: ReconcileResult | None = None
        self._mapping_expanded = False
        self._mapping_auto_expanded = False

        self._workers: list[LoadWorker] = []
        self._jobs: dict[int, tuple] = {}
        self._latest_jobs: dict[str, int] = {}
        self._job_seq = 0
        self._busy_message = ""

        self._build_ui()

    # ---------- 界面搭建 ----------

    def _build_ui(self) -> None:
        root = QVBoxLayout(self)
        root.setContentsMargins(0, 0, 0, 0)
        root.setSpacing(12)

        root.addLayout(self._build_header())
        root.addWidget(self._build_source_card())
        root.addWidget(self._build_mapping_card())
        root.addLayout(self._build_action_row())
        self._result_stack = QStackedWidget()
        self._result_stack.addWidget(self._build_empty_result_page())
        self._result_stack.addWidget(self._build_result_page())
        self._result_stack.setCurrentIndex(0)
        root.addWidget(self._result_stack, 1)

        for side in _SIDES:
            self._reset_mapping_side(side, "请先选择表格")
        self._update_mapping_status()

    def _build_header(self) -> QVBoxLayout:
        title = QLabel("ISRP 收入核对")
        title.setObjectName("PageTitle")
        description = QLabel("按 单据编号 + 客户编码 + 项目 核对销售明细与中台上游收入的收入金额，结果写入新页签")
        description.setObjectName("PageDesc")
        criteria = QLabel(
            f"固定筛选条件：IC={IC_VALUE} · 单据类型={'、'.join(DOC_TYPES)} · 数据来源={DATA_SOURCE}"
            f" · 推送状态={PUSH_STATUS} · 是否参与核对={PARTICIPATE}"
        )
        criteria.setObjectName("MutedSmall")
        header = QVBoxLayout()
        header.setSpacing(3)
        header.addWidget(title)
        header.addWidget(description)
        header.addWidget(criteria)
        return header

    def _build_source_card(self) -> QFrame:
        card = QFrame()
        card.setObjectName("Card")
        layout = QVBoxLayout(card)
        layout.setContentsMargins(16, 12, 16, 12)
        layout.setSpacing(8)

        header = QHBoxLayout()
        header_title = QLabel("数据来源")
        header_title.setObjectName("PanelTitle")
        hint = QLabel("三张表可以是三个独立文件，也可以是同一工作簿中的不同页签")
        hint.setObjectName("MutedSmall")
        header.addWidget(header_title)
        header.addSpacing(8)
        header.addWidget(hint)
        header.addStretch(1)
        layout.addLayout(header)

        self._path_labels: dict[str, ElidedLabel] = {}
        self._choose_buttons: dict[str, QPushButton] = {}
        self._sheet_combos: dict[str, QComboBox] = {}

        for side in _SIDES:
            layout.addLayout(self._build_source_row(side))
        layout.addLayout(self._build_target_row())
        return card

    def _build_source_row(self, side: str) -> QHBoxLayout:
        title = QLabel(_SIDE_TITLES[side])
        title.setObjectName("RowLabel")
        title.setFixedWidth(96)

        path_label = ElidedLabel("未选择文件")
        path_label.setObjectName("Muted")
        path_label.setSizePolicy(QSizePolicy.Policy.Ignored, QSizePolicy.Policy.Preferred)
        path_label.setMinimumWidth(160)
        button = QPushButton("选择文件")
        button.clicked.connect(lambda _checked=False, s=side: self._choose_source_file(s))
        sheet_tag = QLabel("页签")
        sheet_tag.setObjectName("MutedSmall")
        combo = QComboBox()
        combo.setMinimumWidth(190)
        combo.setEnabled(False)
        combo.addItem("请先选择文件", None)
        combo.currentIndexChanged.connect(lambda _index, s=side: self._on_sheet_combo_changed(s))

        row = QHBoxLayout()
        row.setSpacing(8)
        row.addWidget(title)
        row.addWidget(path_label, 1)
        row.addWidget(button)
        row.addWidget(sheet_tag)
        row.addWidget(combo)

        self._path_labels[side] = path_label
        self._choose_buttons[side] = button
        self._sheet_combos[side] = combo
        return row

    def _build_target_row(self) -> QHBoxLayout:
        title = QLabel("结果存放表")
        title.setObjectName("RowLabel")
        title.setFixedWidth(96)

        self._target_path_label = ElidedLabel("未选择文件")
        self._target_path_label.setObjectName("Muted")
        self._target_path_label.setSizePolicy(QSizePolicy.Policy.Ignored, QSizePolicy.Policy.Preferred)
        self._target_path_label.setMinimumWidth(160)
        self._target_button = QPushButton("选择文件")
        self._target_button.clicked.connect(self._choose_target_file)
        hint = QLabel("在文件内新增页签，原有页签不改动")
        hint.setObjectName("MutedSmall")

        row = QHBoxLayout()
        row.setSpacing(8)
        row.addWidget(title)
        row.addWidget(self._target_path_label, 1)
        row.addWidget(self._target_button)
        row.addWidget(hint)
        return row

    def _build_mapping_card(self) -> QFrame:
        card = QFrame()
        card.setObjectName("Card")
        layout = QVBoxLayout(card)
        layout.setContentsMargins(16, 10, 16, 10)
        layout.setSpacing(6)

        header = QHBoxLayout()
        title = QLabel("字段对应")
        title.setObjectName("PanelTitle")
        self._mapping_status = QLabel()
        self._mapping_status.setObjectName("MappingStatus")
        self._mapping_toggle = QPushButton("展开调整")
        self._mapping_toggle.setObjectName("SmallButton")
        self._mapping_toggle.clicked.connect(self._toggle_mapping)
        header.addWidget(title)
        header.addSpacing(8)
        header.addWidget(self._mapping_status)
        header.addStretch(1)
        header.addWidget(self._mapping_toggle)
        layout.addLayout(header)

        self._mapping_body = QWidget()
        body_layout = QVBoxLayout(self._mapping_body)
        body_layout.setContentsMargins(0, 0, 0, 0)
        self._mapping_tabs = QTabWidget()
        self._mapping_tabs.setDocumentMode(True)
        for side in _SIDES:
            self._mapping_tabs.addTab(self._build_mapping_tab(side), f"{_SIDE_TITLES[side]}字段")
        body_layout.addWidget(self._mapping_tabs)
        self._mapping_body.setVisible(False)
        layout.addWidget(self._mapping_body)
        return card

    def _build_mapping_tab(self, side: str) -> QWidget:
        tab = QWidget()
        grid = QGridLayout(tab)
        grid.setContentsMargins(10, 10, 10, 6)
        grid.setHorizontalSpacing(8)
        grid.setVerticalSpacing(8)
        grid.setColumnMinimumWidth(0, 86)
        grid.setColumnMinimumWidth(2, 86)

        for position, spec in enumerate(specs_for(side)):
            row, pair = divmod(position, 2)
            label = QLabel(spec.label)
            label.setObjectName("Muted")
            label.setAlignment(Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter)
            combo = QComboBox()
            combo.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Fixed)
            combo.addItem("请先选择表格", None)
            combo.setEnabled(False)
            combo.currentIndexChanged.connect(
                lambda _index, s=side, k=spec.key: self._on_mapping_changed(s, k)
            )
            grid.addWidget(label, row, pair * 2)
            grid.addWidget(combo, row, pair * 2 + 1)
            self._mapping_combos[side][spec.key] = combo

        grid.setColumnStretch(1, 1)
        grid.setColumnStretch(3, 1)
        return tab

    def _build_action_row(self) -> QHBoxLayout:
        self._run_button = QPushButton("开始核对")
        self._run_button.setObjectName("PrimaryButton")
        self._run_button.clicked.connect(self._start_reconcile)

        sheet_tag = QLabel("新页签名")
        sheet_tag.setObjectName("MutedSmall")
        self._sheet_name_edit = QLineEdit()
        self._sheet_name_edit.setPlaceholderText("核对完成后自动生成")
        self._sheet_name_edit.setMaxLength(31)
        self._sheet_name_edit.setFixedWidth(220)
        self._sheet_name_edit.setEnabled(False)
        self._save_button = QPushButton("保存到新页签")
        self._save_button.setObjectName("PrimaryButton")
        self._save_button.setEnabled(False)
        self._save_button.clicked.connect(self._save_result)

        row = QHBoxLayout()
        row.setSpacing(8)
        row.addWidget(self._run_button)
        row.addStretch(1)
        row.addWidget(sheet_tag)
        row.addWidget(self._sheet_name_edit)
        row.addWidget(self._save_button)
        return row

    def _build_empty_result_page(self) -> QWidget:
        page = QFrame()
        page.setObjectName("Card")
        layout = QVBoxLayout(page)
        layout.setAlignment(Qt.AlignmentFlag.AlignCenter)
        layout.setSpacing(8)
        title = QLabel("核对结果会显示在这里")
        title.setObjectName("DropTitle")
        title.setAlignment(Qt.AlignmentFlag.AlignCenter)
        hint = QLabel("选择三张表并点击“开始核对”，核对完成后可在这里预览并保存到新页签")
        hint.setObjectName("Muted")
        hint.setAlignment(Qt.AlignmentFlag.AlignCenter)
        layout.addStretch(1)
        layout.addWidget(title)
        layout.addWidget(hint)
        layout.addStretch(1)
        return page

    def _build_result_page(self) -> QWidget:
        page = QWidget()
        layout = QVBoxLayout(page)
        layout.setContentsMargins(0, 0, 0, 0)
        layout.setSpacing(8)

        tiles = QHBoxLayout()
        tiles.setSpacing(10)
        self._tile_total = StatTile("核对维度")
        self._tile_matched = StatTile("一致")
        self._tile_diff = StatTile("金额不一致")
        self._tile_only_sales = StatTile("仅销售明细有")
        self._tile_only_mid = StatTile("仅中台有")
        for tile in (
            self._tile_total,
            self._tile_matched,
            self._tile_diff,
            self._tile_only_sales,
            self._tile_only_mid,
        ):
            tiles.addWidget(tile, 1)
        layout.addLayout(tiles)

        self._model = ReconcileResultModel(self)
        self._table = QTableView()
        self._table.setModel(self._model)
        self._table.setObjectName("ResultTable")
        self._table.setAlternatingRowColors(True)
        self._table.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self._table.setSelectionMode(QAbstractItemView.SelectionMode.ExtendedSelection)
        self._table.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self._table.setWordWrap(False)
        self._table.setTextElideMode(Qt.TextElideMode.ElideRight)
        self._table.verticalHeader().setDefaultSectionSize(30)
        header = self._table.horizontalHeader()
        header.setMinimumSectionSize(60)
        header.setStretchLastSection(False)
        for column, width in enumerate(_TABLE_WIDTHS):
            self._table.setColumnWidth(column, width)
            header.setSectionResizeMode(column, QHeaderView.ResizeMode.Interactive)
        layout.addWidget(self._table, 1)

        self._footer_label = QLabel()
        self._footer_label.setObjectName("MutedSmall")
        layout.addWidget(self._footer_label)
        return page

    # ---------- 文件选择 ----------

    def _start_dir(self) -> str:
        start_dir = self._settings.value("last_dir", "", type=str)
        if not os.path.isdir(start_dir):
            start_dir = os.path.expanduser("~")
        return start_dir

    def _choose_source_file(self, side: str) -> None:
        path, _ = QFileDialog.getOpenFileName(
            self, f"选择{_SIDE_TITLES[side]}表", self._start_dir(), _SOURCE_FILTER
        )
        if path:
            self._load_source_file(side, path)

    def _choose_target_file(self) -> None:
        path, _ = QFileDialog.getOpenFileName(self, "选择结果存放的表格", self._start_dir(), _TARGET_FILTER)
        if path:
            self._set_target_path(path)

    def _load_source_file(self, side: str, path: str) -> None:
        path = os.path.abspath(path)
        if not is_supported(path):
            QMessageBox.warning(self, "无法打开", "不支持的文件格式，仅支持 .xlsx、.xlsm 和 .csv 文件。")
            return
        self._settings.setValue("last_dir", os.path.dirname(path))

        state = self._sources[side]
        state.path = path
        state.structure = None
        state.sheet_index = -1
        state.mappings = {}
        self._path_labels[side].setText(path)
        self._choose_buttons[side].setText("更换")

        combo = self._sheet_combos[side]
        combo.blockSignals(True)
        combo.clear()
        combo.addItem("读取中…", None)
        combo.setEnabled(False)
        combo.blockSignals(False)

        self._reset_mapping_side(side, "请先选择页签")
        self._mapping_auto_expanded = False
        self._set_mapping_expanded(False)
        self._update_mapping_status()
        self._invalidate_result()
        self._run_job(
            read_workbook_structure,
            path,
            tag=f"structure:{side}",
            busy_text=f"正在读取{_SIDE_TITLES[side]}表…",
            on_success=lambda structure, s=side, p=path: self._on_structure_loaded(s, p, structure),
            on_error=lambda message, s=side: self._on_structure_failed(s, message),
        )

    def _set_target_path(self, path: str) -> None:
        path = os.path.abspath(path)
        if os.path.splitext(path)[1].lower() not in (".xlsx", ".xlsm"):
            QMessageBox.warning(self, "无法使用该文件", "结果存放的表格仅支持 .xlsx 或 .xlsm 文件。")
            return
        self._settings.setValue("last_dir", os.path.dirname(path))
        self._target_path = path
        self._target_path_label.setText(path)
        self._target_button.setText("更换")
        self._invalidate_result()

    def _on_structure_loaded(self, side: str, path: str, structure: WorkbookStructure) -> None:
        state = self._sources[side]
        if state.path != path:
            return
        state.structure = structure

        combo = self._sheet_combos[side]
        combo.blockSignals(True)
        combo.clear()
        for sheet in structure.sheets:
            text = f"{sheet.name}（隐藏）" if sheet.hidden else sheet.name
            combo.addItem(text, sheet.index)
        first = next((i for i, sheet in enumerate(structure.sheets) if not sheet.hidden), 0)
        if structure.sheets:
            combo.setCurrentIndex(first)
            combo.setEnabled(True)
        else:
            combo.addItem("没有可用页签", None)
            combo.setEnabled(False)
        combo.blockSignals(False)

        if structure.sheets:
            self._apply_sheet_selection(side)
            if self._missing_count() > 0 and not self._mapping_expanded:
                self._set_mapping_expanded(True)
                self._mapping_auto_expanded = True
        else:
            self._reset_mapping_side(side, "没有可用页签")
            self._update_mapping_status()

    def _on_structure_failed(self, side: str, message: str) -> None:
        state = self._sources[side]
        state.structure = None
        state.sheet_index = -1
        combo = self._sheet_combos[side]
        combo.blockSignals(True)
        combo.clear()
        combo.addItem("读取失败", None)
        combo.setEnabled(False)
        combo.blockSignals(False)
        self._reset_mapping_side(side, "请先选择页签")
        self._update_mapping_status()
        QMessageBox.warning(self, "读取失败", message)

    # ---------- 页签切换与字段对应 ----------

    def _on_sheet_combo_changed(self, side: str) -> None:
        self._apply_sheet_selection(side)
        # 之前因为字段缺失自动展开的面板，在切换到字段齐全的页签后自动收起
        if self._mapping_auto_expanded and self._missing_count() == 0:
            self._set_mapping_expanded(False)
            self._mapping_auto_expanded = False
        self._invalidate_result()

    def _apply_sheet_selection(self, side: str) -> None:
        state = self._sources[side]
        if state.structure is None:
            return
        index = self._sheet_combos[side].currentData()
        if index is None:
            return
        state.sheet_index = int(index)
        sheet = next((s for s in state.structure.sheets if s.index == state.sheet_index), None)
        if sheet is None:
            return
        self._populate_mapping(side, sheet)
        self._update_mapping_status()

    def _populate_mapping(self, side: str, sheet: SheetStructure) -> None:
        specs = specs_for(side)
        auto = auto_map_fields(specs, [(f.column, f.name) for f in sheet.fields])
        mappings: dict[str, int | None] = {}
        for spec in specs:
            combo = self._mapping_combos[side][spec.key]
            combo.blockSignals(True)
            combo.clear()
            combo.addItem("（未选择）", None)
            for field in sheet.fields:
                text = f"{field.letter} · {field.name}" if field.name else f"{field.letter} · （未命名）"
                combo.addItem(text, field.column)
            combo.setEnabled(True)
            chosen = auto.get(spec.key)
            index = combo.findData(chosen) if chosen is not None else 0
            if index < 0:
                index = 0
            combo.setCurrentIndex(index)
            combo.blockSignals(False)

            value = combo.currentData()
            mappings[spec.key] = value
            self._set_combo_missing(combo, value is None)
        self._sources[side].mappings = mappings

    def _reset_mapping_side(self, side: str, placeholder: str) -> None:
        self._sources[side].mappings = {}
        for spec in specs_for(side):
            combo = self._mapping_combos[side][spec.key]
            combo.blockSignals(True)
            combo.clear()
            combo.addItem(placeholder, None)
            combo.setCurrentIndex(0)
            combo.setEnabled(False)
            combo.blockSignals(False)
            self._set_combo_missing(combo, False)

    def _on_mapping_changed(self, side: str, key: str) -> None:
        combo = self._mapping_combos[side][key]
        value = combo.currentData()
        self._sources[side].mappings[key] = value
        self._set_combo_missing(combo, value is None)
        self._update_mapping_status()
        self._invalidate_result()

    @staticmethod
    def _set_combo_missing(combo: QComboBox, missing: bool) -> None:
        combo.setProperty("missing", "true" if missing else "false")
        _repolish(combo)

    @staticmethod
    def _side_missing_count(state: _SourceState, side: str) -> int:
        return sum(1 for spec in specs_for(side) if not state.mappings.get(spec.key))

    def _missing_count(self) -> int:
        """已加载页签的源表里，还没有对应到列的字段数。"""
        total = 0
        for side in _SIDES:
            state = self._sources[side]
            if state.structure is not None and state.sheet_index >= 0:
                total += self._side_missing_count(state, side)
        return total

    def _all_loaded(self) -> bool:
        return all(
            self._sources[side].structure is not None and self._sources[side].sheet_index >= 0
            for side in _SIDES
        )

    def _update_mapping_status(self) -> None:
        loaded = [
            side
            for side in _SIDES
            if self._sources[side].structure is not None and self._sources[side].sheet_index >= 0
        ]
        missing = self._missing_count()
        if missing:
            detail = "、".join(
                f"{_SIDE_TITLES[side]} {count} 个"
                for side in loaded
                if (count := self._side_missing_count(self._sources[side], side))
            )
            text = f"还有 {missing} 个字段未对应（{detail}），请展开手动选择"
            state = "warn"
        elif len(loaded) == len(_SIDES):
            text = "已自动对应全部字段，如有出入可展开调整"
            state = "ok"
        else:
            text = "请先选择两张源表，字段会自动按表头匹配"
            state = ""
        self._mapping_status.setText(text)
        self._mapping_status.setProperty("state", state)
        _repolish(self._mapping_status)

    def _set_mapping_expanded(self, expanded: bool) -> None:
        self._mapping_expanded = expanded
        self._mapping_body.setVisible(expanded)
        self._mapping_toggle.setText("收起" if expanded else "展开调整")

    def _toggle_mapping(self) -> None:
        self._mapping_auto_expanded = False
        self._set_mapping_expanded(not self._mapping_expanded)

    # ---------- 开始核对 ----------

    def _validate_inputs(self) -> str:
        problems: list[str] = []
        for side in _SIDES:
            title = _SIDE_TITLES[side]
            state = self._sources[side]
            if not state.path:
                problems.append(f"请选择{title}表")
                continue
            if not os.path.isfile(state.path):
                problems.append(f"{title}表文件不存在，请重新选择")
                continue
            if state.structure is None or state.sheet_index < 0:
                problems.append(f"{title}表还没有读取完成，或没有可用页签")
                continue
            missing = [spec.label for spec in specs_for(side) if not state.mappings.get(spec.key)]
            if missing:
                problems.append(f"{title}表未对应字段：{'、'.join(missing)}")
        if not self._target_path:
            problems.append("请选择结果存放的表格")
        elif not os.path.isfile(self._target_path):
            problems.append("结果存放的表格不存在，请重新选择")
        elif os.path.splitext(self._target_path)[1].lower() not in (".xlsx", ".xlsm"):
            problems.append("结果存放的表格仅支持 .xlsx 或 .xlsm 文件")
        return "\n".join(f"· {problem}" for problem in problems)

    def _source_table(self, side: str) -> SourceTable:
        state = self._sources[side]
        sheet = next(s for s in state.structure.sheets if s.index == state.sheet_index)
        mappings = {key: int(value) for key, value in state.mappings.items() if value}
        return SourceTable(
            label=_SIDE_TITLES[side],
            path=state.path,
            sheet_name=sheet.name,
            sheet_index=state.sheet_index,
            mappings=mappings,
        )

    def _start_reconcile(self) -> None:
        problem = self._validate_inputs()
        if problem:
            QMessageBox.warning(self, "无法开始核对", "请先完成以下设置：\n" + problem)
            return

        self._invalidate_result()
        sales = self._source_table("sales")
        mid = self._source_table("mid")
        self._run_job(
            reconcile_isrp,
            sales,
            mid,
            tag="reconcile",
            busy_text="正在筛选并核对数据…",
            on_success=self._on_reconcile_done,
            on_error=self._on_reconcile_failed,
        )

    def _on_reconcile_done(self, result: ReconcileResult) -> None:
        self._result = result
        self._model.set_rows(result.rows)

        matched = result.count(STATUS_MATCHED)
        diff = result.count(STATUS_AMOUNT_DIFF)
        only_sales = result.count(STATUS_ONLY_SALES)
        only_mid = result.count(STATUS_ONLY_MID)
        self._tile_total.set_value(f"{result.total:,}")
        self._tile_matched.set_value(f"{matched:,}", "ok" if matched else "default")
        self._tile_diff.set_value(f"{diff:,}", "danger" if diff else "default")
        self._tile_only_sales.set_value(f"{only_sales:,}", "warn" if only_sales else "default")
        self._tile_only_mid.set_value(f"{only_mid:,}", "warn" if only_mid else "default")

        footer = (
            f"销售明细筛选后参与核对 {_human_rows(result.sales_rows)} 行，"
            f"中台上游收入筛选后参与核对 {_human_rows(result.mid_rows)} 行；"
            f"共核对 {result.total:,} 个维度。"
        )
        if result.total == 0:
            footer += "没有符合筛选条件的记录。"
        elif matched == result.total:
            footer += "全部一致。"
        else:
            footer += f"存在差异 {result.total - matched:,} 个。"
        self._footer_label.setText(footer)

        self._result_stack.setCurrentIndex(1)
        self._sheet_name_edit.setEnabled(True)
        self._sheet_name_edit.setText(f"核对结果_{datetime.now():%Y%m%d_%H%M}")
        self.status_message.emit(
            f"核对完成：共 {result.total:,} 个维度，金额不一致 {diff:,} 个、"
            f"仅销售明细有 {only_sales:,} 个、仅中台有 {only_mid:,} 个"
        )

    def _on_reconcile_failed(self, message: str) -> None:
        self._invalidate_result()
        self.status_message.emit("核对失败")
        QMessageBox.warning(self, "核对失败", message)

    # ---------- 保存到新页签 ----------

    def _save_result(self) -> None:
        if self._result is None:
            return
        if not self._target_path or not os.path.isfile(self._target_path):
            QMessageBox.warning(self, "无法保存", "请重新选择结果存放的表格。")
            return
        try:
            sheet_name = validate_sheet_name(self._sheet_name_edit.text())
        except UserFacingError as exc:
            QMessageBox.warning(self, "页签名称无效", str(exc))
            return

        self._run_job(
            save_reconcile_result,
            self._target_path,
            sheet_name,
            self._result,
            tag="save",
            busy_text="正在写入新页签…",
            on_success=self._on_save_done,
            on_error=self._on_save_failed,
        )

    def _on_save_done(self, outcome: SaveOutcome) -> None:
        self._sheet_name_edit.setText(outcome.sheet_name)
        self.status_message.emit(
            f"核对结果已保存到 {os.path.basename(outcome.path)} 的新页签“{outcome.sheet_name}”"
        )
        QMessageBox.information(
            self,
            "保存成功",
            "核对结果已保存到新页签。\n\n"
            f"文件：{outcome.path}\n"
            f"新页签：{outcome.sheet_name}\n"
            f"原文件备份：{outcome.backup_path}",
        )

    def _on_save_failed(self, message: str) -> None:
        self.status_message.emit("保存失败")
        QMessageBox.warning(self, "保存失败", message)

    def _invalidate_result(self) -> None:
        self._result = None
        self._model.set_rows([])
        self._result_stack.setCurrentIndex(0)
        self._sheet_name_edit.blockSignals(True)
        self._sheet_name_edit.clear()
        self._sheet_name_edit.blockSignals(False)
        self._sheet_name_edit.setEnabled(False)
        self._update_busy_state()

    # ---------- 后台任务 ----------

    def _run_job(self, func, *args, tag: str, busy_text: str, on_success, on_error=None) -> None:
        self._job_seq += 1
        job_id = self._job_seq
        self._latest_jobs[tag] = job_id
        self._jobs[job_id] = (tag, on_success, on_error)
        self._workers = [worker for worker in self._workers if worker.isRunning()]
        worker = LoadWorker(job_id, func, *args, parent=self)
        worker.succeeded.connect(self._on_job_succeeded)
        worker.failed.connect(self._on_job_failed)
        self._workers.append(worker)
        self._busy_message = busy_text
        self._update_busy_state()
        worker.start()

    def _update_busy_state(self) -> None:
        busy = bool(self._jobs)
        self.busy_changed.emit(busy, self._busy_message if busy else "")
        self._run_button.setEnabled(not busy)
        self._save_button.setEnabled(not busy and self._result is not None)

    def _on_job_succeeded(self, job_id: int, result) -> None:
        job = self._jobs.pop(job_id, None)
        if job is None:
            return
        tag, on_success, _on_error = job
        if self._latest_jobs.get(tag) != job_id:
            self._update_busy_state()
            return
        self._update_busy_state()
        if on_success is not None:
            on_success(result)
        self._update_busy_state()

    def _on_job_failed(self, job_id: int, message: str) -> None:
        job = self._jobs.pop(job_id, None)
        if job is None:
            return
        tag, _on_success, on_error = job
        if self._latest_jobs.get(tag) != job_id:
            self._update_busy_state()
            return
        self._update_busy_state()
        if on_error is not None:
            on_error(message)
        else:
            QMessageBox.warning(self, "操作失败", message)
        self._update_busy_state()

    # ---------- 拖放 / 快捷键入口 ----------

    def _next_empty_slot(self) -> str | None:
        for side in _SIDES:
            if not self._sources[side].path:
                return side
        if not self._target_path:
            return "target"
        return None

    def choose_file(self) -> None:
        slot = self._next_empty_slot()
        if slot is None:
            QMessageBox.information(self, "提示", "三张表都已选择。如需更换，请点击对应行的“更换”按钮。")
            return
        if slot == "target":
            self._choose_target_file()
        else:
            self._choose_source_file(slot)

    def open_path(self, path: str) -> None:
        slot = self._next_empty_slot()
        if slot is None:
            QMessageBox.information(self, "提示", "三张表都已选择。如需更换，请点击对应行的“更换”按钮。")
            return
        if slot == "target":
            self._set_target_path(path)
        else:
            self._load_source_file(slot, path)

    def shutdown(self) -> None:
        for worker in self._workers:
            if worker.isRunning():
                worker.cancel()
        for worker in self._workers:
            if worker.isRunning():
                worker.wait(3000)
