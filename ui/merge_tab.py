# -*- coding: utf-8 -*-
"""ui.merge_tab —— 模块一：多表合并。"""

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
    QRadioButton,
    QSpinBox,
    QVBoxLayout,
    QWidget,
)

from core.common import has_illegal_filename_chars, is_reserved_filename
from core.excel_guard import (
    FORMULA_BLOCK_ALL,
    FORMULA_EVALUATE_OR_BLOCK,
    FORMULA_EVALUATE_OR_WARN,
)
from core.merger import MODE_MULTI_SHEET, MODE_SINGLE_SHEET, MergeOptions, MergeResult
from workers.merge_worker import MergeHeaderDetectWorker, MergeWorker
from workers.runner import TaskRunner

from .motion import MaterialButton
from .settings import user_settings
from .widgets import BentoCard, BentoGrid, FileListPanel, make_scroll_area, open_output_location

_FORMULA_ITEMS = (
    ("读取公式实际值 · 异常阻止", FORMULA_EVALUATE_OR_BLOCK),
    ("读取公式实际值 · 异常告警", FORMULA_EVALUATE_OR_WARN),
    ("禁止含公式文件", FORMULA_BLOCK_ALL),
)


class MergeTab(QWidget):
    """多表合并页签。

    只做三件事：收集参数 → 交给后台线程 → 把结果回显到日志。
    """

    def __init__(self, runner: TaskRunner, parent: Optional[QWidget] = None) -> None:
        super().__init__(parent)
        self.runner = runner
        self.scan_runner = TaskRunner(runner.log_panel, self, manages_progress=False)
        self._detect_token = 0
        self._busy = False
        self._output_touched = False
        self._last_output = ""
        self._build_ui()
        self._load_settings()
        self._sync_mode()

    def shutdown_scans(self, msecs: int = 3000) -> bool:
        ok = self.scan_runner.shutdown(msecs, quiet=True)
        self.scan_runner.release_finished()
        return ok

    # ------------------------------------------------------------------
    def _build_ui(self) -> None:
        self.setObjectName("WorkspacePage")
        self.file_panel = FileListPanel(
            title="01  待合并文件",
            subtitle="支持拖入、Ctrl+V 粘贴、排序调整合并顺序",
            excel_only=True,
            hint_text="把多个 Excel 文件或整个文件夹拖到这里（支持 Ctrl+V 粘贴）",
        )
        self.file_panel.filesChanged.connect(self._on_files_changed)
        self.file_panel.message.connect(self._log)

        mode_box = BentoCard("02  合并方式", parent=self)
        self.radio_single = QRadioButton("模式 A · 合并到同一个 Sheet")
        self.radio_multi = QRadioButton("模式 B · 每个文件保留为独立 Sheet")
        self.radio_single.setChecked(True)
        self.mode_group = QButtonGroup(self)
        self.mode_group.addButton(self.radio_single)
        self.mode_group.addButton(self.radio_multi)
        self.radio_single.toggled.connect(self._sync_mode)

        self.all_sheets_check = QCheckBox("合并每个文件的全部工作表")
        self.all_sheets_check.setToolTip(
            "勾选后遍历每个工作簿中的所有 Sheet（自动忽略工作表序号设置）"
        )
        self.all_sheets_check.toggled.connect(self._sync_mode)

        mode_box.body.addWidget(self.radio_single)
        mode_box.body.addWidget(self.radio_multi)
        mode_box.body.addWidget(self.all_sheets_check)
        mode_box.body.addStretch(1)

        style_box = BentoCard("03  表头、样式与校验", parent=self)
        self.header_spin = QSpinBox()
        self.header_spin.setRange(1, 9999)
        self.header_spin.setValue(1)
        self.header_spin.setMaximumWidth(76)
        self.header_spin.setToolTip("表头所在行号，兼容带大标题的台账（默认第 1 行）")

        self.btn_detect_header = MaterialButton("自动识别")
        self.btn_detect_header.setObjectName("ChipButton")
        self.btn_detect_header.setToolTip("自动扫描首份文件并识别真实表头行号")
        self.btn_detect_header.setEnabled(False)
        self.btn_detect_header.clicked.connect(self._on_detect_header)

        self.sheet_spin = QSpinBox()
        self.sheet_spin.setRange(1, 99)
        self.sheet_spin.setValue(1)
        self.sheet_spin.setMaximumWidth(76)
        self.sheet_spin.setToolTip("每个文件读取第几个工作表（默认第 1 个）")

        parameter_row = QHBoxLayout()
        parameter_row.setSpacing(6)
        parameter_row.addWidget(QLabel("表头行"))
        parameter_row.addWidget(self.header_spin, 1)
        parameter_row.addWidget(self.btn_detect_header)
        parameter_row.addSpacing(4)
        parameter_row.addWidget(QLabel("工作表"))
        parameter_row.addWidget(self.sheet_spin, 1)
        style_box.body.addLayout(parameter_row)

        self.keep_style_check = QCheckBox("保留原表样式（字体 / 底色 / 边框 / 数字格式）")
        self.keep_style_check.setToolTip(
            "勾选：openpyxl 逐行拷贝值与样式（慢但保真）；\n"
            "不勾选：pandas 极速合并（适合纯数据大表）"
        )
        self.keep_style_check.toggled.connect(self._on_keep_style_toggled)
        style_box.body.addWidget(self.keep_style_check)

        self.source_check = QCheckBox("新增来源列（仅模式 A）")
        self.source_check.toggled.connect(self._sync_source)
        self.source_name_edit = QLineEdit("来源文件名")
        self.source_name_edit.setEnabled(False)
        self.source_name_edit.setMaximumWidth(150)
        self.source_name_edit.setToolTip("新增来源列的表头名称")
        source_row = QHBoxLayout()
        source_row.setSpacing(6)
        source_row.addWidget(self.source_check)
        source_row.addWidget(self.source_name_edit, 1)
        style_box.body.addLayout(source_row)

        self.formula_combo = QComboBox()
        for label, value in _FORMULA_ITEMS:
            self.formula_combo.addItem(label, value)
        self.formula_combo.setToolTip(
            "遇到缺少缓存的公式时自动本地求值；遇到公式错误(#DIV/0!等)或外部引用时按此策略处理"
        )
        formula_row = QHBoxLayout()
        formula_row.setSpacing(8)
        formula_row.addWidget(QLabel("公式校验"))
        formula_row.addWidget(self.formula_combo, 1)
        style_box.body.addLayout(formula_row)
        style_box.body.addStretch(1)

        self.engine_label = QLabel("pandas · 极速")
        self.engine_label.setObjectName("EngineBadge")
        style_box.add_action(self.engine_label)

        output_box = BentoCard("04  输出与执行", parent=self)
        self.output_edit = QLineEdit()
        self.output_edit.setPlaceholderText("合并结果的保存目录")
        self.output_edit.textEdited.connect(self._on_output_edited)
        self.output_name_edit = QLineEdit("合并结果.xlsx")
        self.output_name_edit.setPlaceholderText("例如：2026年结算汇总.xlsx")
        self.output_name_edit.setToolTip("只需填写文件名；省略 .xlsx 时会自动补充")
        self.output_name_edit.textEdited.connect(self._on_output_edited)

        self.btn_browse = MaterialButton("选择…")
        self.btn_browse.setObjectName("TonalButton")
        self.btn_browse.clicked.connect(self._on_browse_output)

        self.chip_date = MaterialButton("+日期")
        self.chip_date.setObjectName("ChipButton")
        self.chip_date.setToolTip("在文件名中追加当前日期 (YYYYMMDD)")
        self.chip_date.clicked.connect(lambda: self._apply_name_chip("date"))

        self.chip_time = MaterialButton("+时间")
        self.chip_time.setObjectName("ChipButton")
        self.chip_time.setToolTip("在文件名中追加当前日期时间 (YYYYMMDD_HHMM)")
        self.chip_time.clicked.connect(lambda: self._apply_name_chip("time"))

        self.chip_folder = MaterialButton("用目录名")
        self.chip_folder.setObjectName("ChipButton")
        self.chip_folder.setToolTip("使用保存目录名称作为输出文件名")
        self.chip_folder.clicked.connect(lambda: self._apply_name_chip("folder"))

        self.btn_open_result = MaterialButton("打开目录")
        self.btn_open_result.setObjectName("QuietButton")
        self.btn_open_result.setEnabled(False)
        self.btn_open_result.setMinimumWidth(88)
        self.btn_open_result.clicked.connect(self._on_open_result)

        out_form = QFormLayout()
        out_form.setHorizontalSpacing(10)
        out_form.setVerticalSpacing(7)
        path_row = QHBoxLayout()
        path_row.setSpacing(8)
        path_row.addWidget(self.output_edit, 1)
        path_row.addWidget(self.btn_browse)
        name_row = QHBoxLayout()
        name_row.setSpacing(6)
        name_row.addWidget(self.output_name_edit, 1)
        name_row.addWidget(self.chip_date)
        name_row.addWidget(self.chip_time)
        name_row.addWidget(self.chip_folder)
        name_row.addWidget(self.btn_open_result)
        out_form.addRow("保存目录", path_row)
        out_form.addRow("文件命名", name_row)
        output_box.body.addLayout(out_form)

        self.btn_run = MaterialButton("开始合并")
        self.btn_run.setObjectName("PrimaryButton")
        self.btn_run.setMinimumHeight(36)
        self.btn_run.clicked.connect(self._on_run)
        output_box.add_action(self.btn_run)

        self.bento_grid = BentoGrid(self)
        self.bento_grid.add_card(self.file_panel, 0, 0, 7, 2)
        self.bento_grid.add_card(mode_box, 0, 7, 5)
        self.bento_grid.add_card(style_box, 1, 7, 5)
        self.bento_grid.add_card(output_box, 2, 0, 12)

        root = QVBoxLayout(self)
        root.setContentsMargins(0, 2, 0, 0)
        root.addWidget(make_scroll_area(self, self.bento_grid), 1)

    # ------------------------------------------------------------------
    # 用户习惯
    # ------------------------------------------------------------------
    def _load_settings(self) -> None:
        settings = user_settings()
        mode = settings.value("merge/mode", MODE_SINGLE_SHEET, type=str)
        self.radio_multi.setChecked(mode == MODE_MULTI_SHEET)
        self.radio_single.setChecked(mode != MODE_MULTI_SHEET)
        self.all_sheets_check.setChecked(settings.value("merge/merge_all_sheets", False, type=bool))
        self.header_spin.setValue(settings.value("merge/header_row", 1, type=int))
        self.sheet_spin.setValue(settings.value("merge/sheet_index", 1, type=int))
        self.keep_style_check.setChecked(settings.value("merge/keep_style", False, type=bool))
        self.source_check.setChecked(settings.value("merge/add_source", False, type=bool))
        self.source_name_edit.setText(settings.value("merge/source_name", "来源文件名", type=str))
        policy = settings.value("merge/formula_policy", FORMULA_EVALUATE_OR_BLOCK, type=str)
        idx = self.formula_combo.findData(policy)
        if idx >= 0:
            self.formula_combo.setCurrentIndex(idx)
        self.file_panel.recursive_check.setChecked(
            settings.value("merge/recursive", True, type=bool)
        )
        output = settings.value("merge/output_path", "", type=str).strip()
        output_dir = settings.value("merge/output_dir", "", type=str).strip()
        output_name = settings.value("merge/output_name", "", type=str).strip()
        if not output_dir and output:
            output_dir = os.path.dirname(output)
        if not output_name and output:
            output_name = os.path.basename(output)
        if output_dir:
            self.output_edit.setText(output_dir)
        if output_name:
            self.output_name_edit.setText(output_name)
        self._output_touched = bool(output_dir or output_name)

    def save_settings(self) -> None:
        settings = user_settings()
        settings.setValue(
            "merge/mode", MODE_SINGLE_SHEET if self.radio_single.isChecked() else MODE_MULTI_SHEET
        )
        settings.setValue("merge/merge_all_sheets", self.all_sheets_check.isChecked())
        settings.setValue("merge/header_row", self.header_spin.value())
        settings.setValue("merge/sheet_index", self.sheet_spin.value())
        settings.setValue("merge/keep_style", self.keep_style_check.isChecked())
        settings.setValue("merge/add_source", self.source_check.isChecked())
        settings.setValue("merge/source_name", self.source_name_edit.text())
        settings.setValue("merge/formula_policy", self.formula_combo.currentData())
        settings.setValue("merge/recursive", self.file_panel.recursive_check.isChecked())
        settings.setValue("merge/output_dir", self.output_edit.text().strip())
        settings.setValue("merge/output_name", self.output_name_edit.text().strip())
        settings.setValue("merge/output_path", self._output_path())

    # ------------------------------------------------------------------
    # 交互联动
    # ------------------------------------------------------------------
    def _sync_mode(self) -> None:
        is_single = self.radio_single.isChecked()
        self.source_check.setEnabled(is_single and not self._busy)
        self.sheet_spin.setEnabled(not self.all_sheets_check.isChecked() and not self._busy)
        if not is_single:
            self.source_name_edit.setEnabled(False)
        else:
            self._sync_source()
        self._update_engine_label()

    def _sync_source(self) -> None:
        self.source_name_edit.setEnabled(
            not self._busy and self.radio_single.isChecked() and self.source_check.isChecked()
        )

    def _on_keep_style_toggled(self) -> None:
        self._update_engine_label()

    def _update_engine_label(self) -> None:
        if self.keep_style_check.isChecked():
            self.engine_label.setText("openpyxl · 保真")
            detail = "逐单元格拷贝值与样式，速度较慢"
            if not self.radio_single.isChecked():
                detail += "；模式 B 会整表原样复制"
            self.engine_label.setToolTip(detail)
        else:
            self.engine_label.setText("pandas · 极速")
            self.engine_label.setToolTip("仅保留数据，不保留字体、底色、边框等样式")

    def _on_files_changed(self, files: List[str]) -> None:
        self.btn_detect_header.setEnabled(bool(files) and not self._busy)
        if self._output_touched or not files:
            return
        folder = os.path.dirname(files[0])
        stamp = datetime.now().strftime("%Y%m%d_%H%M")
        self.output_edit.setText(folder)
        self.output_name_edit.setText(f"合并结果_{stamp}.xlsx")

    def _on_detect_header(self) -> None:
        files = self.file_panel.files()
        if not files:
            return
        self._detect_token += 1
        token = self._detect_token
        sheet_idx = 0 if self.all_sheets_check.isChecked() else self.sheet_spin.value() - 1
        worker = MergeHeaderDetectWorker(files[0], sheet_idx)
        self.scan_runner.start(
            worker,
            on_success=lambda res, t=token: self._on_header_detected(res, t),
            on_failed=lambda msg, t=token: self._on_detect_failed(msg, t),
            chain=True,
        )

    def _on_header_detected(self, result: object, token: int) -> None:
        if token != self._detect_token or not isinstance(result, tuple):
            return
        row_num, columns = result
        if not self._busy:
            self.header_spin.setValue(int(row_num))
        preview = "、".join(columns[:6]) + ("…" if len(columns) > 6 else "")
        self._log(f"自动识别表头：第 {row_num} 行（{preview}）", "success")

    def _on_detect_failed(self, message: str, token: int) -> None:
        if token != self._detect_token:
            return
        self._log(f"表头识别失败：{message}", "warn")

    def _apply_name_chip(self, kind: str) -> None:
        raw = self.output_name_edit.text().strip() or "合并结果.xlsx"
        has_ext = raw.lower().endswith(".xlsx")
        stem = raw[:-5] if has_ext else raw
        if kind == "date":
            tag = datetime.now().strftime("%Y%m%d")
            if not stem.endswith(tag):
                stem = f"{stem}_{tag}"
        elif kind == "time":
            tag = datetime.now().strftime("%Y%m%d_%H%M")
            if not stem.endswith(tag):
                stem = f"{stem}_{tag}"
        elif kind == "folder":
            folder = self.output_edit.text().strip()
            base = os.path.basename(os.path.normpath(folder)) if folder else ""
            stem = f"{base}_合并" if base else "合并结果"
        self.output_name_edit.setText(f"{stem}.xlsx")
        self._output_touched = True

    def _on_output_edited(self, _text: str) -> None:
        self._output_touched = True

    def _on_browse_output(self) -> None:
        folder = QFileDialog.getExistingDirectory(
            self, "选择合并结果保存目录", self.output_edit.text().strip()
        )
        if folder:
            self.output_edit.setText(folder)
            self._output_touched = True

    def _log(self, message: str, level: str = "info") -> None:
        self.runner.log(message, level)

    # ------------------------------------------------------------------
    # 执行
    # ------------------------------------------------------------------
    def _output_path(self) -> str:
        directory = self.output_edit.text().strip()
        filename = self.output_name_edit.text().strip()
        if not directory or not filename:
            return ""
        if not filename.lower().endswith(".xlsx"):
            filename += ".xlsx"
        return os.path.join(directory, filename)

    def _collect_options(self) -> Optional[MergeOptions]:
        files = self.file_panel.files()
        if not files:
            QMessageBox.warning(self, "提示", "请先添加需要合并的 Excel 文件")
            return None

        directory = self.output_edit.text().strip()
        filename = self.output_name_edit.text().strip()
        if not directory:
            QMessageBox.warning(self, "提示", "请指定合并结果保存目录")
            return None
        if not filename:
            QMessageBox.warning(self, "提示", "请填写合并结果的文件命名")
            return None
        if os.path.basename(filename) != filename or has_illegal_filename_chars(filename):
            QMessageBox.warning(self, "提示", "文件命名不能包含路径或非法字符")
            return None
        if filename.endswith((" ", ".")):
            QMessageBox.warning(self, "提示", "文件命名不能以空格或点结尾")
            return None
        stem = filename[:-5] if filename.lower().endswith(".xlsx") else filename
        if not stem.strip() or is_reserved_filename(stem):
            QMessageBox.warning(self, "提示", "文件命名为空或命中 Windows 保留名，请重新输入")
            return None
        output = self._output_path()

        source_col = self.source_check.isChecked() and self.radio_single.isChecked()
        if source_col and not self.source_name_edit.text().strip():
            QMessageBox.warning(self, "提示", "请填写来源列名称")
            return None

        return MergeOptions(
            files=files,
            output_path=output,
            mode=MODE_SINGLE_SHEET if self.radio_single.isChecked() else MODE_MULTI_SHEET,
            header_row=self.header_spin.value(),
            keep_style=self.keep_style_check.isChecked(),
            add_source_column=source_col,
            source_column_name=self.source_name_edit.text().strip() or "来源文件名",
            sheet_index=self.sheet_spin.value() - 1,
            formula_policy=str(self.formula_combo.currentData() or FORMULA_EVALUATE_OR_BLOCK),
            merge_all_sheets=self.all_sheets_check.isChecked(),
        )

    def _on_run(self) -> None:
        options = self._collect_options()
        if options is None:
            return

        notice = self.file_panel.filter_notice()
        if notice and QMessageBox.question(
            self, "确认合并范围", notice + f"继续合并全部 {len(options.files)} 个文件？",
            QMessageBox.Yes | QMessageBox.No, QMessageBox.No,
        ) != QMessageBox.Yes:
            return
        self.save_settings()
        worker = MergeWorker(options)
        started = self.runner.start(
            worker,
            on_success=self._on_success,
            on_failed=self._on_failed,
        )
        if not started:
            return

    def _on_success(self, result: object) -> None:
        assert isinstance(result, MergeResult)
        self._last_output = result.output_path
        self.output_edit.setText(os.path.dirname(result.output_path))
        self.output_name_edit.setText(os.path.basename(result.output_path))
        self.btn_open_result.setEnabled(True)
        self._log(result.describe(), "success")
        QMessageBox.information(
            self,
            "合并完成",
            f"{result.describe()}\n\n输出文件：\n{result.output_path}",
        )

    def _on_failed(self, message: str) -> None:
        QMessageBox.critical(self, "合并失败", message)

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
        """任务执行期间禁用所有操作控件。"""
        self._busy = busy
        self.file_panel.set_controls_enabled(not busy)
        for widget in (
            self.radio_single,
            self.radio_multi,
            self.all_sheets_check,
            self.header_spin,
            self.sheet_spin,
            self.keep_style_check,
            self.source_check,
            self.source_name_edit,
            self.formula_combo,
            self.output_edit,
            self.output_name_edit,
            self.btn_browse,
            self.chip_date,
            self.chip_time,
            self.chip_folder,
            self.btn_run,
        ):
            widget.setEnabled(not busy)
        self.btn_detect_header.setEnabled(not busy and bool(self.file_panel.files()))
        self.btn_open_result.setEnabled(not busy and bool(self._last_output))
        if not busy:
            self._sync_mode()
