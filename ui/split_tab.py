# -*- coding: utf-8 -*-
"""ui.split_tab —— 模块二：按列拆分。

动态联动链路（全部走后台线程，不卡界面）：

``拖入/选择文件`` → ``SheetScanWorker`` → 填充 Sheet 下拉框
``Sheet / 表头行变化`` → ``ColumnScanWorker`` → 填充"拆分依据列"下拉框
``点击开始`` → ``SplitWorker`` → 日志 + 结果弹窗
"""

from __future__ import annotations

import os
from datetime import datetime
from typing import List, Optional

from PySide6.QtWidgets import (
    QButtonGroup,
    QCheckBox,
    QComboBox,
    QFileDialog,
    QFormLayout,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QMessageBox,
    QPushButton,
    QRadioButton,
    QSpinBox,
    QVBoxLayout,
    QWidget,
)

from core.splitter import MODE_FILES, MODE_SHEETS, SplitOptions, SplitResult
from workers.runner import TaskRunner
from workers.split_worker import ColumnScanWorker, SheetScanWorker, SplitWorker

from .drop_list import SingleFilePicker
from .settings import user_settings
from .widgets import BentoCard, BentoGrid, make_scroll_area, open_output_location


class SplitTab(QWidget):
    """按列拆分页签。"""

    def __init__(self, runner: TaskRunner, parent: Optional[QWidget] = None) -> None:
        super().__init__(parent)
        self.runner = runner
        # 扫描任务用独立的调度器，避免与拆分主任务互斥；
        # 它不驱动进度条、不发忙碌信号，所以不会干扰正在运行的主任务
        self.scan_runner = TaskRunner(runner.log_panel, self, manages_progress=False)
        self._output_touched = False
        self._busy = False                 # 主任务是否正在执行（防止迟到的扫描回调恢复控件）
        self._sheet_scan_token = 0
        self._column_scan_token = 0
        self._last_output = ""
        self._build_ui()
        self._load_settings()
        self._sync_mode()

    def shutdown_scans(self, msecs: int = 3000) -> bool:
        """关闭窗口前等待扫描线程退出（必须在窗口销毁前调用）。"""
        ok = self.scan_runner.shutdown(msecs, quiet=True)
        self.scan_runner.release_finished()
        return ok

    # ------------------------------------------------------------------
    def _build_ui(self) -> None:
        self.setObjectName("WorkspacePage")
        source_box = BentoCard("01  源文件", "一次处理一个工作簿，选择后自动读取结构", self)
        self.file_picker = SingleFilePicker("选择要拆分的 Excel 文件")
        self.file_picker.fileChanged.connect(self._on_file_changed)
        self.file_picker.rejectedPaths.connect(self._on_rejected_paths)
        source_box.body.addWidget(self.file_picker)

        link_box = BentoCard("02  工作表与拆分列", parent=self)
        self.sheet_combo = QComboBox()
        self.sheet_combo.setEnabled(False)
        self.sheet_combo.currentTextChanged.connect(self._on_sheet_or_header_changed)
        self.header_spin = QSpinBox()
        self.header_spin.setRange(1, 9999)
        self.header_spin.setValue(1)
        self.header_spin.valueChanged.connect(self._on_sheet_or_header_changed)
        self.column_combo = QComboBox()
        self.column_combo.setEnabled(False)
        self.btn_rescan = QPushButton("重新读取")
        self.btn_rescan.setObjectName("TonalButton")
        self.btn_rescan.setEnabled(False)
        self.btn_rescan.clicked.connect(self._scan_columns)

        col_row = QHBoxLayout()
        col_row.setSpacing(8)
        col_row.addWidget(self.column_combo, 1)
        col_row.addWidget(self.btn_rescan)
        form = QFormLayout()
        form.setHorizontalSpacing(10)
        form.setVerticalSpacing(8)
        form.addRow("工作表", self.sheet_combo)
        form.addRow("表头行", self.header_spin)
        form.addRow("拆分依据列", col_row)
        link_box.body.addLayout(form)

        mode_box = BentoCard("03  拆分方式", parent=self)
        self.radio_files = QRadioButton("模式 A · 按列值拆为多个独立 .xlsx 文件")
        self.radio_sheets = QRadioButton("模式 B · 拆为同一工作簿中的多个 Sheet")
        self.radio_files.setChecked(True)
        self.mode_group = QButtonGroup(self)
        self.mode_group.addButton(self.radio_files)
        self.mode_group.addButton(self.radio_sheets)
        self.radio_files.toggled.connect(self._sync_mode)
        mode_box.body.addWidget(self.radio_files)
        mode_box.body.addWidget(self.radio_sheets)

        self.keep_style_check = QCheckBox("保留原表样式（含标题区与表头格式）")
        self.keep_style_check.setToolTip(
            "勾选：每个子表都完整保留原表的标题区与表头格式（openpyxl 逐行拷贝）；\n"
            "不勾选：pandas 极速拆分，仅保留数据"
        )
        self.keep_style_check.toggled.connect(self._update_engine_label)
        mode_box.body.addWidget(self.keep_style_check)
        self.engine_label = QLabel("pandas · 极速")
        self.engine_label.setObjectName("EngineBadge")
        mode_box.add_action(self.engine_label)

        output_box = BentoCard("04  输出与执行", parent=self)
        self.dir_edit = QLineEdit()
        self.dir_edit.setPlaceholderText("模式 A：拆分结果保存目录")
        self.dir_edit.textEdited.connect(self._on_output_edited)
        self.btn_browse_dir = QPushButton("选择…")
        self.btn_browse_dir.setObjectName("TonalButton")
        self.btn_browse_dir.clicked.connect(self._on_browse_dir)
        dir_row = QHBoxLayout()
        dir_row.setSpacing(8)
        dir_row.addWidget(self.dir_edit, 1)
        dir_row.addWidget(self.btn_browse_dir)

        self.file_edit = QLineEdit()
        self.file_edit.setPlaceholderText("模式 B：输出工作簿 .xlsx 路径")
        self.file_edit.textEdited.connect(self._on_output_edited)
        self.btn_browse_file = QPushButton("选择…")
        self.btn_browse_file.setObjectName("TonalButton")
        self.btn_browse_file.clicked.connect(self._on_browse_file)
        file_row = QHBoxLayout()
        file_row.setSpacing(8)
        file_row.addWidget(self.file_edit, 1)
        file_row.addWidget(self.btn_browse_file)

        out_form = QFormLayout()
        out_form.setHorizontalSpacing(10)
        out_form.setVerticalSpacing(8)
        out_form.addRow("输出目录", dir_row)
        out_form.addRow("输出工作簿", file_row)
        output_box.body.addLayout(out_form)

        self.btn_open_result = QPushButton("打开目录")
        self.btn_open_result.setObjectName("QuietButton")
        self.btn_open_result.setEnabled(False)
        self.btn_open_result.clicked.connect(self._on_open_result)
        self.btn_run = QPushButton("开始拆分")
        self.btn_run.setObjectName("PrimaryButton")
        self.btn_run.setMinimumHeight(38)
        self.btn_run.clicked.connect(self._on_run)
        output_box.add_action(self.btn_open_result)
        output_box.add_action(self.btn_run)

        self.bento_grid = BentoGrid(self)
        self.bento_grid.add_card(source_box, 0, 0, 12)
        self.bento_grid.add_card(link_box, 1, 0, 5)
        self.bento_grid.add_card(mode_box, 1, 5, 7)
        self.bento_grid.add_card(output_box, 2, 0, 12)

        root = QVBoxLayout(self)
        root.setContentsMargins(0, 6, 0, 0)
        root.addWidget(make_scroll_area(self, self.bento_grid), 1)

    # ------------------------------------------------------------------
    # 用户习惯
    # ------------------------------------------------------------------
    def _load_settings(self) -> None:
        settings = user_settings()
        mode = settings.value("split/mode", MODE_FILES, type=str)
        self.radio_sheets.setChecked(mode == MODE_SHEETS)
        self.radio_files.setChecked(mode != MODE_SHEETS)
        self.header_spin.setValue(settings.value("split/header_row", 1, type=int))
        self.keep_style_check.setChecked(settings.value("split/keep_style", False, type=bool))
        output_dir = settings.value("split/output_dir", "", type=str).strip()
        output_path = settings.value("split/output_path", "", type=str).strip()
        if output_dir:
            self.dir_edit.setText(output_dir)
        if output_path:
            self.file_edit.setText(output_path)
        self._output_touched = bool(output_dir or output_path)

    def save_settings(self) -> None:
        settings = user_settings()
        settings.setValue("split/mode", MODE_FILES if self.radio_files.isChecked() else MODE_SHEETS)
        settings.setValue("split/header_row", self.header_spin.value())
        settings.setValue("split/keep_style", self.keep_style_check.isChecked())
        settings.setValue("split/output_dir", self.dir_edit.text().strip())
        settings.setValue("split/output_path", self.file_edit.text().strip())

    # ------------------------------------------------------------------
    # 联动
    # ------------------------------------------------------------------
    def _log(self, message: str, level: str = "info") -> None:
        self.runner.log(message, level)

    def _on_file_changed(self, path: str) -> None:
        self.sheet_combo.clear()
        self.column_combo.clear()
        self.sheet_combo.setEnabled(False)
        self.column_combo.setEnabled(False)
        self.btn_rescan.setEnabled(False)
        # 作废上一份文件尚未返回的"列名扫描"结果，避免旧列名短暂回填
        self._column_scan_token += 1

        if not path:
            return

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
        self._sheet_scan_token += 1
        token = self._sheet_scan_token
        worker = SheetScanWorker(path)
        # chain=True：上一份文件的扫描可能还没结束，不等它，直接并行启动；
        # 过期结果由 token 在回调里丢弃。否则"快速连续换文件"会让新文件的扫描被忙碌检查挡掉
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
            return  # 过期结果（用户已换文件），丢弃

        names: List[str] = list(result or [])
        self.sheet_combo.blockSignals(True)
        self.sheet_combo.clear()
        self.sheet_combo.addItems(names)
        self.sheet_combo.blockSignals(False)

        if self._busy:
            return  # 主任务执行期间只更新数据，不恢复控件、不接力扫描
        self.sheet_combo.setEnabled(bool(names))
        self.btn_rescan.setEnabled(bool(names))
        if names:
            # 接力启动：此时上一个扫描线程可能尚未完全退出
            self._scan_columns()

    def _on_sheet_or_header_changed(self, *_args) -> None:
        if self.sheet_combo.count() == 0 or not self.file_picker.file_path:
            return
        self._scan_columns()

    def _scan_columns(self) -> None:
        path = self.file_picker.file_path
        sheet = self.sheet_combo.currentText()
        if not path or not sheet:
            return
        self._column_scan_token += 1
        token = self._column_scan_token
        worker = ColumnScanWorker(path, sheet, self.header_spin.value())
        self.scan_runner.start(
            worker,
            on_success=lambda result, t=token: self._on_columns_loaded(result, t),
            on_failed=lambda message, t=token: self._on_scan_failed(
                message, t, self._column_scan_token
            ),
            chain=True,
        )

    def _on_columns_loaded(self, result: object, token: int = 0) -> None:
        if token and token != self._column_scan_token:
            return  # 过期结果，丢弃

        columns: List[str] = list(result or [])
        current = self.column_combo.currentText()
        self.column_combo.clear()
        self.column_combo.addItems(columns)
        if current and current in columns:
            self.column_combo.setCurrentText(current)
        if not self._busy:
            self.column_combo.setEnabled(bool(columns))

    def _on_scan_failed(self, message: str, token: int, current_token: int) -> None:
        if token != current_token:
            return  # 用户已切换文件/Sheet/表头行，旧任务的失败不再打断当前操作
        self._log(f"读取失败：{message}", "error")
        QMessageBox.critical(self, "读取失败", message)

    # ------------------------------------------------------------------
    def _sync_mode(self) -> None:
        is_files = self.radio_files.isChecked()
        self.dir_edit.setEnabled(is_files)
        self.btn_browse_dir.setEnabled(is_files)
        self.file_edit.setEnabled(not is_files)
        self.btn_browse_file.setEnabled(not is_files)
        self._update_engine_label()

    def _update_engine_label(self) -> None:
        if self.keep_style_check.isChecked():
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
        if not self.sheet_combo.currentText():
            QMessageBox.warning(self, "提示", "未读取到工作表，请检查文件")
            return None
        if not self.column_combo.currentText():
            QMessageBox.warning(self, "提示", "请选择拆分依据列")
            return None

        is_files = self.radio_files.isChecked()
        if is_files and not self.dir_edit.text().strip():
            QMessageBox.warning(self, "提示", "请指定输出目录")
            return None
        if not is_files and not self.file_edit.text().strip():
            QMessageBox.warning(self, "提示", "请指定输出工作簿路径")
            return None

        return SplitOptions(
            source_path=source,
            sheet_name=self.sheet_combo.currentText(),
            header_row=self.header_spin.value(),
            split_column=self.column_combo.currentText(),
            mode=MODE_FILES if is_files else MODE_SHEETS,
            keep_style=self.keep_style_check.isChecked(),
            output_dir=self.dir_edit.text().strip(),
            output_path=self.file_edit.text().strip(),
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
                os.path.dirname(result.outputs[0]) if result.mode == MODE_FILES else result.outputs[0]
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
            self.sheet_combo,
            self.header_spin,
            self.column_combo,
            self.btn_rescan,
            self.radio_files,
            self.radio_sheets,
            self.keep_style_check,
            self.dir_edit,
            self.btn_browse_dir,
            self.file_edit,
            self.btn_browse_file,
            self.btn_run,
        ):
            widget.setEnabled(not busy)
        self.btn_open_result.setEnabled(not busy and bool(self._last_output))
        if not busy:
            self.sheet_combo.setEnabled(self.sheet_combo.count() > 0)
            self.column_combo.setEnabled(self.column_combo.count() > 0)
            self.btn_rescan.setEnabled(self.sheet_combo.count() > 0)
            self._sync_mode()
