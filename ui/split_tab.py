# -*- coding: utf-8 -*-
"""ui.split_tab —— 模块二：表格拆分。

动态联动链路（全部走后台线程，不卡界面）：

``拖入/选择文件`` → ``SheetScanWorker`` → 填充 Sheet 下拉框
``Sheet / 表头行变化`` → ``ColumnScanWorker`` → 填充"拆分依据列"下拉框（支持模糊筛选）
``点击自动识别`` → ``HeaderDetectWorker`` → 自动定位最佳表头行
``拆分列变化`` → ``SplitPreviewWorker`` → 实时预览分组数量与公式告警
``点击开始`` → ``SplitWorker`` → 日志 + 结果弹窗
"""

from __future__ import annotations

import os
from datetime import datetime
from typing import List, Optional

from PySide6.QtCore import QTimer, Qt
from PySide6.QtWidgets import (
    QButtonGroup,
    QCheckBox,
    QComboBox,
    QCompleter,
    QFileDialog,
    QFormLayout,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QListWidget,
    QListWidgetItem,
    QMessageBox,
    QRadioButton,
    QSpinBox,
    QWidget,
)

from core.common import EMPTY_KEY_LABEL, has_illegal_filename_chars, is_reserved_filename
from core.excel_guard import (
    SplitCache,
    FORMULA_BLOCK_ALL,
    FORMULA_EVALUATE_OR_BLOCK,
    FORMULA_EVALUATE_OR_WARN,
    SplitColumnPreview,
)
from core.splitter import MODE_FILES, MODE_SHEETS, MODE_WORKSHEETS, SplitOptions, SplitResult
from workers.runner import TaskRunner
from workers.split_worker import (
    ColumnScanWorker,
    HeaderDetectWorker,
    SheetScanWorker,
    WorksheetScanWorker,
    SplitPreviewWorker,
    SplitWorker,
)

from .drop_list import SingleFilePicker
from .motion import MaterialButton
from .settings import user_settings
from .page import WorkspacePage
from .widgets import BentoCard, open_output_location

_FORMULA_ITEMS = (
    ("读取公式实际值 · 异常阻止", FORMULA_EVALUATE_OR_BLOCK),
    ("读取公式实际值 · 异常告警", FORMULA_EVALUATE_OR_WARN),
    ("禁止含公式文件", FORMULA_BLOCK_ALL),
)


class SplitTab(WorkspacePage):
    """表格拆分页签。"""

    def __init__(self, runner: TaskRunner, parent: Optional[QWidget] = None) -> None:
        super().__init__(runner, parent)
        self._output_touched = False
        self._sheet_scan_token = 0
        self._column_scan_token = 0
        self._columns_pending = False
        self._detect_token = 0
        self._preview_token = 0
        self._cache = SplitCache()
        self._last_output = ""

        self._preview_timer = QTimer(self)
        self._preview_timer.setSingleShot(True)
        self._preview_timer.setInterval(220)
        self._preview_timer.timeout.connect(self._run_split_preview)

        self._build_ui()
        self._load_settings()
        self._sync_mode()

    def shutdown_scans(self, msecs: int = 3000) -> bool:
        """关闭窗口前等待扫描线程退出（必须在窗口销毁前调用）。"""
        self._preview_timer.stop()
        return super().shutdown_scans(msecs)

    # ------------------------------------------------------------------
    def receive_paths(self, paths: List[str]) -> None:
        self.file_picker.receive_paths(paths)

    def _build_ui(self) -> None:
        source_box = BentoCard("01  源文件", "一次处理一个工作簿，按列值分组或按工作表导出", self)
        self.file_badge = QLabel("未选择文件", self)
        self.file_badge.setObjectName("InfoBadge")
        source_box.add_action(self.file_badge)

        self.file_picker = SingleFilePicker("选择要拆分的 Excel 文件")
        self.file_picker.fileChanged.connect(self._on_file_changed)
        self.file_picker.rejectedPaths.connect(self._on_rejected_paths)
        source_box.body.addWidget(self.file_picker)

        link_box = BentoCard("02  拆分依据", parent=self)
        self.basis = QComboBox()
        self.basis.addItems(["按列值拆分", "按工作表拆分"])
        self.basis.currentIndexChanged.connect(self._change_basis)
        link_box.add_action(self.basis)
        self.sheet_combo = QComboBox()
        self.sheet_combo.setEnabled(False)
        self.sheet_combo.currentTextChanged.connect(self._on_sheet_or_header_changed)

        self.header_spin = QSpinBox()
        self.header_spin.setRange(1, 9999)
        self.header_spin.setValue(1)
        self.header_spin.valueChanged.connect(self._on_sheet_or_header_changed)

        self.btn_detect_header = MaterialButton("自动识别")
        self.btn_detect_header.setObjectName("ChipButton")
        self.btn_detect_header.setEnabled(False)
        self.btn_detect_header.setToolTip("自动识别真实表头所在行（跳过大标题行与空行）")
        self.btn_detect_header.clicked.connect(self._on_detect_header)

        header_row_layout = QHBoxLayout()
        header_row_layout.setSpacing(6)
        header_row_layout.addWidget(self.header_spin, 1)
        header_row_layout.addWidget(self.btn_detect_header)

        self.column_combo = QComboBox()
        self.column_combo.setEnabled(False)
        self.column_combo.setEditable(True)
        self.column_combo.setInsertPolicy(QComboBox.NoInsert)
        if self.column_combo.lineEdit() is not None:
            self.column_combo.lineEdit().setPlaceholderText("输入关键字模糊筛选或选择拆分列…")
        self._column_completer = QCompleter(self.column_combo.model(), self.column_combo)
        self._column_completer.setFilterMode(Qt.MatchContains)
        self._column_completer.setCaseSensitivity(Qt.CaseInsensitive)
        self._column_completer.setCompletionMode(QCompleter.PopupCompletion)
        self.column_combo.setCompleter(self._column_completer)
        self.column_combo.currentTextChanged.connect(self._schedule_split_preview)

        self.btn_rescan = MaterialButton("重新读取")
        self.btn_rescan.setObjectName("TonalButton")
        self.btn_rescan.setEnabled(False)
        self.btn_rescan.clicked.connect(self._scan_columns)

        col_row = QHBoxLayout()
        col_row.setSpacing(6)
        col_row.addWidget(self.column_combo, 1)
        col_row.addWidget(self.btn_rescan)

        form = QFormLayout()
        form.setHorizontalSpacing(10)
        form.setVerticalSpacing(7)
        form.addRow("工作表", self.sheet_combo)
        form.addRow("表头行", header_row_layout)
        form.addRow("拆分依据列", col_row)
        self.column_form = form
        link_box.body.addLayout(form)

        self.sheet_list = QListWidget()
        self.sheet_list.setAccessibleName("要导出的工作表")
        self.sheet_list.setMaximumHeight(150)
        self.sheet_list.setMinimumHeight(95)
        self.sheet_list.itemChanged.connect(self._sheet_count)
        link_box.body.addWidget(self.sheet_list)
        actions = QHBoxLayout()
        self.sheet_actions = QWidget()
        actions.setContentsMargins(0, 0, 0, 0)
        self.sheet_actions.setLayout(actions)
        for label, state in (("默认勾选", None), ("全选", True), ("清空", False)):
            button = MaterialButton(label)
            button.setObjectName("ChipButton")
            button.clicked.connect(lambda _, value=state: self._select_sheets(value))
            actions.addWidget(button)
        link_box.body.addWidget(self.sheet_actions)

        self.split_preview_label = QLabel("选择文件与拆分列后可实时预览分组分布")
        self.split_preview_label.setObjectName("SplitPreviewPill")
        self.split_preview_label.setWordWrap(True)
        link_box.body.addWidget(self.split_preview_label)

        mode_box = BentoCard("03  拆分方式与校验", parent=self)
        self.radio_files = QRadioButton("模式 A · 按列值拆为多个独立 .xlsx 文件")
        self.radio_sheets = QRadioButton("模式 B · 拆为同一工作簿中的多个 Sheet")
        self.radio_files.setChecked(True)
        self.mode_group = QButtonGroup(self)
        self.mode_group.addButton(self.radio_files)
        self.mode_group.addButton(self.radio_sheets)
        self.radio_files.toggled.connect(self._sync_mode)
        mode_box.body.addWidget(self.radio_files)
        mode_box.body.addWidget(self.radio_sheets)
        self.sheet_hint = QLabel(
            "每张勾选的工作表导出为一个 .xlsx 文件，重名自动编号。\n"
            "默认跳过隐藏表和空表。手动勾选的隐藏表将可见。\n"
            "保留常用样式（.xls 仅数据），公式转为结果值。"
        )
        self.sheet_hint.setWordWrap(True)
        mode_box.body.addWidget(self.sheet_hint)

        self.keep_style_check = QCheckBox("保留原表样式（含标题区与表头格式）")
        self.keep_style_check.setToolTip(
            "勾选：每个子表都完整保留原表的标题区与表头格式（openpyxl 逐行拷贝）；\n"
            "不勾选：pandas 极速拆分，仅保留数据"
        )
        self.keep_style_check.toggled.connect(self._update_engine_label)
        mode_box.body.addWidget(self.keep_style_check)

        self.empty_label_edit = QLineEdit(EMPTY_KEY_LABEL)
        self.empty_label_edit.setMaximumWidth(110)
        self.empty_label_edit.setPlaceholderText("未分类")
        self.empty_label_edit.setToolTip("拆分依据列为空值时归入该分组名称")
        self.empty_label_edit.textChanged.connect(self._schedule_split_preview)

        self.formula_combo = QComboBox()
        for label, value in _FORMULA_ITEMS:
            self.formula_combo.addItem(label, value)
        self.formula_combo.currentIndexChanged.connect(self._schedule_split_preview)

        guard_row = QHBoxLayout()
        guard_row.setSpacing(6)
        self.empty_caption = QLabel("空值归类")
        guard_row.addWidget(self.empty_caption)
        guard_row.addWidget(self.empty_label_edit)
        guard_row.addSpacing(4)
        guard_row.addWidget(QLabel("公式校验"))
        guard_row.addWidget(self.formula_combo, 1)
        mode_box.body.addLayout(guard_row)
        mode_box.body.addStretch(1)

        self.engine_label = QLabel("pandas · 极速")
        self.engine_label.setObjectName("EngineBadge")
        mode_box.add_action(self.engine_label)

        output_box = BentoCard("04  输出与执行", parent=self)
        self.dir_edit = QLineEdit()
        self.dir_edit.setPlaceholderText("拆分结果保存目录")
        self.dir_edit.textEdited.connect(self._on_output_edited)
        self.btn_browse_dir = MaterialButton("选择…")
        self.btn_browse_dir.setObjectName("TonalButton")
        self.btn_browse_dir.clicked.connect(self._on_browse_dir)
        dir_row = QHBoxLayout()
        dir_row.setSpacing(8)
        dir_row.addWidget(self.dir_edit, 1)
        dir_row.addWidget(self.btn_browse_dir)

        self.file_edit = QLineEdit()
        self.file_edit.setPlaceholderText("模式 B：输出工作簿 .xlsx 路径")
        self.file_edit.textEdited.connect(self._on_output_edited)
        self.btn_browse_file = MaterialButton("选择…")
        self.btn_browse_file.setObjectName("TonalButton")
        self.btn_browse_file.clicked.connect(self._on_browse_file)
        file_row = QHBoxLayout()
        file_row.setSpacing(8)
        file_row.addWidget(self.file_edit, 1)
        file_row.addWidget(self.btn_browse_file)

        out_form = QFormLayout()
        out_form.setHorizontalSpacing(10)
        out_form.setVerticalSpacing(7)
        out_form.addRow("输出目录", dir_row)
        out_form.addRow("输出工作簿", file_row)
        self.output_form = out_form
        output_box.body.addLayout(out_form)

        self.btn_open_result = MaterialButton("打开目录")
        self.btn_open_result.setObjectName("QuietButton")
        self.btn_open_result.setEnabled(False)
        self.btn_open_result.clicked.connect(self._on_open_result)
        self.btn_run = MaterialButton("开始拆分")
        self.btn_run.setObjectName("PrimaryButton")
        self.btn_run.setMinimumHeight(36)
        self.btn_run.clicked.connect(self._on_run)
        output_box.add_action(self.btn_open_result)
        output_box.add_action(self.btn_run)

        self.bento_grid.add_card(source_box, 0, 0, 12)
        self.bento_grid.add_card(link_box, 1, 0, 6)
        self.bento_grid.add_card(mode_box, 1, 6, 6)
        self.bento_grid.add_card(output_box, 2, 0, 12)

        self._mount_grid()

    # ------------------------------------------------------------------
    # 用户习惯
    # ------------------------------------------------------------------
    def _load_settings(self) -> None:
        settings = user_settings()
        self.basis.setCurrentIndex(int(settings.value("split/by_sheet", False, type=bool)))
        mode = settings.value("split/mode", MODE_FILES, type=str)
        self.radio_sheets.setChecked(mode == MODE_SHEETS)
        self.radio_files.setChecked(mode != MODE_SHEETS)
        self.header_spin.setValue(settings.value("split/header_row", 1, type=int))
        self.keep_style_check.setChecked(settings.value("split/keep_style", False, type=bool))
        empty_label = settings.value("split/empty_label", EMPTY_KEY_LABEL, type=str).strip()
        if empty_label:
            self.empty_label_edit.setText(empty_label)
        policy = settings.value("split/formula_policy", FORMULA_EVALUATE_OR_BLOCK, type=str)
        idx = self.formula_combo.findData(policy)
        if idx >= 0:
            self.formula_combo.setCurrentIndex(idx)
        output_dir = settings.value("split/output_dir", "", type=str).strip()
        output_path = settings.value("split/output_path", "", type=str).strip()
        if output_dir:
            self.dir_edit.setText(output_dir)
        if output_path:
            self.file_edit.setText(output_path)
        self._output_touched = bool(output_dir or output_path)

    def save_settings(self) -> None:
        settings = user_settings()
        settings.setValue("split/by_sheet", self.by_sheet)
        settings.setValue("split/mode", MODE_FILES if self.radio_files.isChecked() else MODE_SHEETS)
        settings.setValue("split/header_row", self.header_spin.value())
        settings.setValue("split/keep_style", self.keep_style_check.isChecked())
        settings.setValue("split/empty_label", self.empty_label_edit.text().strip() or EMPTY_KEY_LABEL)
        settings.setValue("split/formula_policy", self.formula_combo.currentData())
        settings.setValue("split/output_dir", self.dir_edit.text().strip())
        settings.setValue("split/output_path", self.file_edit.text().strip())

    # ------------------------------------------------------------------
    # 联动
    # ------------------------------------------------------------------
    def _set_preview_pill(self, text: str, state: str = "idle") -> None:
        self.split_preview_label.setText(text)
        self.split_preview_label.setProperty("state", state)
        self.split_preview_label.style().unpolish(self.split_preview_label)
        self.split_preview_label.style().polish(self.split_preview_label)

    @property
    def by_sheet(self) -> bool:
        return self.basis.currentIndex() == 1

    def _change_basis(self) -> None:
        self._sync_mode()
        self.bento_grid.refresh()
        self._on_file_changed(self.file_picker.file_path)

    def _select_sheets(self, state=None) -> None:
        self.sheet_list.blockSignals(True)
        for index in range(self.sheet_list.count()):
            item = self.sheet_list.item(index)
            checked = item.data(Qt.UserRole).recommended if state is None else state
            item.setCheckState(Qt.Checked if checked else Qt.Unchecked)
        self.sheet_list.blockSignals(False)
        self._sheet_count()

    def _selected_sheets(self):
        return [item.data(Qt.UserRole).name for i in range(self.sheet_list.count())
                if (item := self.sheet_list.item(i)).checkState() == Qt.Checked]

    def _sheet_count(self) -> None:
        count = len(self._selected_sheets())
        self._set_preview_pill(f"已勾选 {count} / {self.sheet_list.count()} 张表，预计输出 {count} 个文件")
        self.btn_run.setEnabled(bool(count) and not self._busy)

    def _on_file_changed(self, path: str) -> None:
        self.sheet_list.clear()
        self._columns_pending = False
        self.btn_run.setEnabled(False)
        self.sheet_combo.clear()
        self.column_combo.clear()
        self.sheet_combo.setEnabled(False)
        self.column_combo.setEnabled(False)
        self.btn_rescan.setEnabled(False)
        self.btn_detect_header.setEnabled(False)
        self._sheet_scan_token += 1
        self._detect_token += 1
        self._column_scan_token += 1
        self._cache = SplitCache()
        self._preview_token += 1
        self._preview_timer.stop()

        if not path:
            self.file_badge.setText("未选择文件")
            self._set_preview_pill("选择文件后勾选要导出的工作表" if self.by_sheet else "选择文件与拆分列后可实时预览分组分布")
            return

        self.file_badge.setText(f"读取中：{os.path.basename(path)}")
        self._set_preview_pill("正在扫描工作表结构…")

        if not self._output_touched:
            folder = os.path.dirname(path)
            stem = os.path.splitext(os.path.basename(path))[0]
            stamp = datetime.now().strftime("%Y%m%d_%H%M")
            self.dir_edit.setText(os.path.join(folder, f"{stem}_拆分_{stamp}"))
            self.file_edit.setText(os.path.join(folder, f"{stem}_拆分_{stamp}.xlsx"))

        self._scan_sheets(path)

    def _on_rejected_paths(self, paths: List[str]) -> None:
        if not paths:
            self._log("未在拖入的内容中找到 Excel 文件", "warn")
            return
        shown = "、".join(os.path.basename(p) for p in paths[:3])
        more = "…" if len(paths) > 3 else ""
        self._log(f"已忽略额外的 {len(paths)} 个文件（拆分只处理单个文件）：{shown}{more}", "warn")

    def _scan_sheets(self, path: str) -> None:
        token = self._sheet_scan_token
        worker = WorksheetScanWorker(path) if self.by_sheet else SheetScanWorker(path)
        self.scan_runner.start(
            worker,
            on_success=lambda result, t=token: self._on_sheets_loaded(result, t),
            on_failed=lambda message, t=token: self._on_scan_failed(
                message, t, self._sheet_scan_token
            ),
            chain=True,
        )

    def _on_sheets_loaded(self, result: object, token: int = 0) -> None:
        if token and token != self._sheet_scan_token:
            return

        if self.by_sheet:
            self.sheet_list.clear()
            for choice in result or []:
                flags = [label for label, yes in (("隐藏", choice.hidden), ("空表", choice.empty)) if yes]
                suffix = f"  〔{' · '.join(flags)}〕" if flags else ""
                item = QListWidgetItem(choice.name + suffix)
                item.setData(Qt.UserRole, choice)
                self.sheet_list.addItem(item)
            self.file_badge.setText(f"共 {self.sheet_list.count()} 个工作表")
            self._select_sheets()
            return
        names: List[str] = list(result or [])
        self.sheet_combo.blockSignals(True)
        self.sheet_combo.clear()
        self.sheet_combo.addItems(names)
        self.sheet_combo.blockSignals(False)
        self.file_badge.setText(f"共 {len(names)} 个工作表" if names else "无可用工作表")

        self.sheet_combo.setEnabled(bool(names) and not self._busy)
        self.btn_rescan.setEnabled(bool(names) and not self._busy)
        self.btn_detect_header.setEnabled(bool(names) and not self._busy)
        if names:
            self._scan_columns()

    def _on_sheet_or_header_changed(self, *_args) -> None:
        if self.sheet_combo.count() == 0 or not self.file_picker.file_path:
            return
        self._scan_columns()

    def _on_detect_header(self) -> None:
        path = self.file_picker.file_path
        sheet = self.sheet_combo.currentText()
        if not path or not sheet:
            return
        self._detect_token += 1
        token = self._detect_token
        worker = HeaderDetectWorker(path, sheet)
        self.scan_runner.start(
            worker,
            on_success=lambda res, t=token: self._on_header_detected(res, t),
            on_failed=lambda msg, t=token: self._on_scan_failed(msg, t, self._detect_token),
            chain=True,
        )

    def _on_header_detected(self, result: object, token: int) -> None:
        if token != self._detect_token or not isinstance(result, tuple):
            return
        row_num, columns = result
        if self._busy:
            return
        # 表头识别与初次读列可能并行。识别成功后旧行号的列结果不得回填。
        self._column_scan_token += 1
        self.header_spin.blockSignals(True)
        self.header_spin.setValue(int(row_num))
        self.header_spin.blockSignals(False)
        self._on_columns_loaded(columns, self._column_scan_token)
        self._log(f"自动识别表头：第 {row_num} 行（共 {len(columns)} 列）", "success")

    def _scan_columns(self) -> None:
        self._detect_token += 1
        self._cache = SplitCache()
        self._preview_token += 1
        self._preview_timer.stop()
        path = self.file_picker.file_path
        sheet = self.sheet_combo.currentText()
        if not path or not sheet:
            return
        self._columns_pending = True
        self.column_combo.setEnabled(False)
        self.btn_run.setEnabled(False)
        self._set_preview_pill("正在读取表头…")
        self._column_scan_token += 1
        token = self._column_scan_token
        worker = ColumnScanWorker(path, sheet, self.header_spin.value())
        self.scan_runner.start(
            worker,
            on_success=lambda result, t=token: self._on_columns_loaded(result, t),
            on_failed=lambda message, t=token: self._on_columns_failed(message, t),
            chain=True,
        )

    def _on_columns_failed(self, message, token):
        if token == self._column_scan_token:
            self._on_columns_loaded([], token)
            self._on_scan_failed(message, token, self._column_scan_token)

    def _on_columns_loaded(self, result: object, token: int = 0) -> None:
        if token and token != self._column_scan_token:
            return

        self._columns_pending = False
        self._preview_token += 1
        self._preview_timer.stop()
        columns: List[str] = list(result or [])
        current = self.column_combo.currentText()
        self.column_combo.blockSignals(True)
        self.column_combo.clear()
        self.column_combo.addItems(columns)
        if current and current in columns:
            self.column_combo.setCurrentText(current)
        elif columns:
            self.column_combo.setCurrentIndex(0)
        self.column_combo.blockSignals(False)
        self._column_completer.setModel(self.column_combo.model())

        self.column_combo.setEnabled(bool(columns) and not self._busy)
        self.btn_run.setEnabled(bool(columns) and not self._busy)
        if columns:
            self._schedule_split_preview()
        else:
            self._set_preview_pill("当前表头行未检测到有效列名", "warn")

    def _schedule_split_preview(self, *_args) -> None:
        self._preview_token += 1
        self._preview_timer.stop()
        if self._columns_pending or self.by_sheet:
            return
        path = self.file_picker.file_path
        sheet = self.sheet_combo.currentText()
        col = self.column_combo.currentText().strip()
        if not path or not sheet or not col:
            return
        valid_cols = [self.column_combo.itemText(i) for i in range(self.column_combo.count())]
        if valid_cols and col not in valid_cols:
            return
        self._set_preview_pill("正在统计分组…")
        self._preview_timer.start()

    def _run_split_preview(self) -> None:
        if self._busy or self.scan_runner.busy:
            self._preview_timer.start()
            return
        path = self.file_picker.file_path
        sheet = self.sheet_combo.currentText()
        col = self.column_combo.currentText().strip()
        if not path or not sheet or not col:
            return
        token = self._preview_token
        worker = SplitPreviewWorker(
            path,
            sheet,
            self.header_spin.value(),
            col,
            empty_label=self.empty_label_edit.text().strip() or EMPTY_KEY_LABEL,
            formula_policy=str(self.formula_combo.currentData() or FORMULA_EVALUATE_OR_BLOCK),
            cache=self._cache,
        )
        self.scan_runner.start(
            worker,
            on_success=lambda res, t=token: self._on_split_preview_ready(res, t),
            on_failed=lambda msg, t=token: self._on_preview_failed(msg, t),
            chain=True,
        )

    def _on_preview_failed(self, message: str, token: int) -> None:
        if token == self._preview_token:
            self._set_preview_pill("分组预览失败，请查看日志", "warn")
            self._log(f"分组预览失败：{message}", "warn")

    def _on_split_preview_ready(self, result: object, token: int) -> None:
        if token != self._preview_token or not isinstance(result, SplitColumnPreview):
            return
        if result.total_rows == 0:
            self._set_preview_pill("当前工作表在所选表头行之后没有数据行", "warn")
            return
        samples = " · ".join(f"{k}({cnt})" for k, cnt in result.top_groups[:5])
        if result.group_count > 5:
            samples += "…"
        summary = f"预计 {result.group_count} 组 · {result.total_rows} 行：{samples}"
        if result.formula_warning:
            self._set_preview_pill(f"{summary}  |  ⚠ {result.formula_warning}", "warn")
        else:
            self._set_preview_pill(summary, "success")

    def _on_scan_failed(self, message: str, token: int, current_token: int) -> None:
        if token != current_token:
            return
        self.file_badge.setText("读取失败")
        self._set_preview_pill("文件或工作表读取失败", "danger")
        self._log(f"读取失败：{message}", "error")
        QMessageBox.critical(self, "读取失败", message)

    # ------------------------------------------------------------------
    def _sync_mode(self) -> None:
        whole = self.by_sheet
        for row in range(self.column_form.rowCount()):
            self.column_form.setRowVisible(row, not whole)
        for widget in (self.sheet_list, self.sheet_actions, self.sheet_hint):
            widget.setVisible(whole)
        for widget in (self.radio_files, self.radio_sheets, self.keep_style_check,
                       self.empty_caption, self.empty_label_edit):
            widget.setVisible(not whole)
        self.output_form.setRowVisible(1, not whole)
        is_files = whole or self.radio_files.isChecked()
        if whole:
            self.btn_run.setEnabled(not self._busy and bool(self._selected_sheets()))
        self.dir_edit.setEnabled(is_files and not self._busy)
        self.btn_browse_dir.setEnabled(is_files and not self._busy)
        self.file_edit.setEnabled(not is_files and not self._busy)
        self.btn_browse_file.setEnabled(not is_files and not self._busy)
        self._update_engine_label()

    def _update_engine_label(self) -> None:
        if self.by_sheet:
            self.engine_label.setText("整表导出")
            self.engine_label.setToolTip("按原工作表名称生成独立文件")
        elif self.keep_style_check.isChecked():
            self.engine_label.setText("openpyxl · 保真")
            self.engine_label.setToolTip("保留标题区、表头、行高、列宽与合并单元格")
        else:
            self.engine_label.setText("pandas · 极速")
            self.engine_label.setToolTip("仅保留数据，不保留原表样式")

    def _on_output_edited(self, _text: str) -> None:
        self._output_touched = True

    def _on_browse_dir(self) -> None:
        folder = QFileDialog.getExistingDirectory(self, "选择拆分输出目录", self.dir_edit.text().strip())
        if folder:
            self.dir_edit.setText(folder)
            self._output_touched = True

    def _on_browse_file(self) -> None:
        path, _ = QFileDialog.getSaveFileName(
            self, "选择输出工作簿", self.file_edit.text().strip(), "Excel 工作簿 (*.xlsx)"
        )
        if path:
            if not path.lower().endswith(".xlsx"):
                path += ".xlsx"
            self.file_edit.setText(path)
            self._output_touched = True

    # ------------------------------------------------------------------
    # 执行
    # ------------------------------------------------------------------
    def _collect_options(self) -> Optional[SplitOptions]:
        source = self.file_picker.file_path
        if not source:
            QMessageBox.warning(self, "提示", "请先选择要拆分的 Excel 文件")
            return None
        if self.by_sheet:
            selected = self._selected_sheets()
            if not selected:
                QMessageBox.warning(self, "提示", "请至少勾选一张工作表")
                return None
            if not self.dir_edit.text().strip():
                QMessageBox.warning(self, "提示", "请指定输出目录")
                return None
            return SplitOptions(source_path=source, mode=MODE_WORKSHEETS,
                                selected_sheets=selected, output_dir=self.dir_edit.text().strip(),
                                formula_policy=self.formula_combo.currentData())
        if self._columns_pending or not self.column_combo.count():
            QMessageBox.warning(self, "提示", "尚未读取到列名，请等待扫描完成或重新读取")
            return None
        if not self.sheet_combo.currentText():
            QMessageBox.warning(self, "提示", "未读取到工作表，请检查文件")
            return None
        split_col = self.column_combo.currentText().strip()
        if not split_col:
            QMessageBox.warning(self, "提示", "请选择拆分依据列")
            return None
        valid_cols = [self.column_combo.itemText(i) for i in range(self.column_combo.count())]
        if valid_cols and split_col not in valid_cols:
            QMessageBox.warning(self, "提示", f"未找到列名「{split_col}」，请从下拉列表中选择有效列名")
            return None

        is_files = self.radio_files.isChecked()
        out_dir = self.dir_edit.text().strip()
        out_file = self.file_edit.text().strip()
        if is_files and not out_dir:
            QMessageBox.warning(self, "提示", "请指定输出目录")
            return None
        if not is_files:
            if not out_file:
                QMessageBox.warning(self, "提示", "请指定输出工作簿路径")
                return None
            fname = os.path.basename(out_file)
            if not fname or has_illegal_filename_chars(fname) or fname.endswith((" ", ".")):
                QMessageBox.warning(self, "提示", "输出工作簿文件名不合法（包含非法字符或以空格/点结尾）")
                return None
            stem = fname[:-5] if fname.lower().endswith(".xlsx") else fname
            if not stem.strip() or is_reserved_filename(stem):
                QMessageBox.warning(self, "提示", "输出工作簿名称为空或命中 Windows 保留名")
                return None

        return SplitOptions(
            source_path=source,
            sheet_name=self.sheet_combo.currentText(),
            header_row=self.header_spin.value(),
            split_column=split_col,
            mode=MODE_FILES if is_files else MODE_SHEETS,
            keep_style=self.keep_style_check.isChecked(),
            output_dir=out_dir,
            output_path=out_file,
            cache=self._cache,
            empty_label=self.empty_label_edit.text().strip() or EMPTY_KEY_LABEL,
            formula_policy=str(self.formula_combo.currentData() or FORMULA_EVALUATE_OR_BLOCK),
        )

    def _on_run(self) -> None:
        options = self._collect_options()
        if options is None:
            return

        self.save_settings()
        worker = SplitWorker(options)
        self.runner.start(worker, on_success=self._on_success, on_failed=self._on_failed)

    def _on_success(self, result: object) -> None:
        assert isinstance(result, SplitResult)
        if result.outputs:
            self._last_output = (
                os.path.dirname(result.outputs[0]) if result.mode != MODE_SHEETS else result.outputs[0]
            )
            self.btn_open_result.setEnabled(True)
        self._log(result.describe(), "success")
        for key, rows in result.rows_by_group.items():
            self._log(f"    {key}：{rows} 行", "info")

        detail = "\n".join(result.outputs[:8])
        if len(result.outputs) > 8:
            detail += f"\n… 共 {len(result.outputs)} 个文件"
        QMessageBox.information(self, "拆分完成", f"{result.describe()}\n\n输出位置：\n{detail}")

    def _on_failed(self, message: str) -> None:
        QMessageBox.critical(self, "拆分失败", message)

    def _on_open_result(self) -> None:
        if not self._last_output:
            return
        try:
            open_output_location(self._last_output)
        except OSError as exc:
            self._log(str(exc), "error")
            QMessageBox.warning(self, "无法打开输出位置", str(exc))

    # ------------------------------------------------------------------
    def set_busy(self, busy: bool) -> None:
        self._busy = busy
        for widget in (
            self.file_picker,
            self.basis,
            self.sheet_list,
            self.sheet_actions,
            self.sheet_combo,
            self.header_spin,
            self.column_combo,
            self.btn_rescan,
            self.btn_detect_header,
            self.radio_files,
            self.radio_sheets,
            self.keep_style_check,
            self.empty_label_edit,
            self.formula_combo,
            self.dir_edit,
            self.btn_browse_dir,
            self.file_edit,
            self.btn_browse_file,
            self.btn_run,
        ):
            widget.setEnabled(not busy)
        self.btn_open_result.setEnabled(not busy and bool(self._last_output))
        if not busy:
            has_sheets = self.sheet_combo.count() > 0
            self.sheet_combo.setEnabled(has_sheets)
            ready = self.column_combo.count() > 0 and not self._columns_pending
            self.column_combo.setEnabled(ready)
            self.btn_run.setEnabled(ready)
            self.btn_rescan.setEnabled(has_sheets)
            self.btn_detect_header.setEnabled(has_sheets)
            self._sync_mode()
