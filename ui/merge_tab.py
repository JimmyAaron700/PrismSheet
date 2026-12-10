# -*- coding: utf-8 -*-
"""ui.merge_tab —— 模块一：多表合并。"""

from __future__ import annotations

import os
from datetime import datetime
from typing import List, Optional

from PySide6.QtWidgets import (
    QButtonGroup,
    QCheckBox,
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

from core.common import has_illegal_filename_chars, is_reserved_filename
from core.merger import MODE_MULTI_SHEET, MODE_SINGLE_SHEET, MergeOptions, MergeResult
from workers.merge_worker import MergeWorker
from workers.runner import TaskRunner

from .settings import user_settings
from .widgets import BentoCard, BentoGrid, FileListPanel, make_scroll_area, open_output_location


class MergeTab(QWidget):
    """多表合并页签。

    只做三件事：收集参数 → 交给后台线程 → 把结果回显到日志。
    """

    def __init__(self, runner: TaskRunner, parent: Optional[QWidget] = None) -> None:
        super().__init__(parent)
        self.runner = runner
        self._output_touched = False
        self._last_output = ""
        self._build_ui()
        self._load_settings()
        self._sync_mode()

    # ------------------------------------------------------------------
    def _build_ui(self) -> None:
        self.setObjectName("WorkspacePage")
        self.file_panel = FileListPanel(
            title="01  待合并文件",
            subtitle="可拖入多个工作簿或整个文件夹，自动扫描并去重",
            excel_only=True,
            hint_text="把多个 Excel 文件或整个文件夹拖到这里",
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
        mode_box.body.addWidget(self.radio_single)
        mode_box.body.addWidget(self.radio_multi)

        style_box = BentoCard("03  表头与样式", parent=self)
        self.header_spin = QSpinBox()
        self.header_spin.setRange(1, 9999)
        self.header_spin.setValue(1)
        self.header_spin.setToolTip("表头所在行号，兼容带大标题的台账（默认第 1 行）")
        self.sheet_spin = QSpinBox()
        self.sheet_spin.setRange(1, 99)
        self.sheet_spin.setValue(1)
        self.sheet_spin.setToolTip("每个文件读取第几个工作表（默认第 1 个）")

        parameter_row = QHBoxLayout()
        parameter_row.setSpacing(8)
        parameter_row.addWidget(QLabel("表头行"))
        parameter_row.addWidget(self.header_spin, 1)
        parameter_row.addSpacing(8)
        parameter_row.addWidget(QLabel("工作表序号"))
        parameter_row.addWidget(self.sheet_spin, 1)
        style_box.body.addLayout(parameter_row)

        self.keep_style_check = QCheckBox("保留原表样式（字体 / 底色 / 边框 / 数字格式）")
        self.keep_style_check.setToolTip(
            "勾选：openpyxl 逐行拷贝值与样式（慢但保真）；\n"
            "不勾选：pandas 极速合并（适合纯数据大表）"
        )
        self.keep_style_check.toggled.connect(self._on_keep_style_toggled)
        style_box.body.addWidget(self.keep_style_check)

        self.source_check = QCheckBox("新增来源文件名列（仅模式 A）")
        self.source_check.toggled.connect(self._sync_source)
        self.source_name_edit = QLineEdit("来源文件名")
        self.source_name_edit.setEnabled(False)
        self.source_name_edit.setMaximumWidth(180)
        self.source_name_edit.setToolTip("新增来源列的表头名称")
        source_row = QHBoxLayout()
        source_row.setSpacing(8)
        source_row.addWidget(self.source_check)
        source_row.addWidget(self.source_name_edit)
        style_box.body.addLayout(source_row)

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

        self.btn_browse = QPushButton("选择…")
        self.btn_browse.setObjectName("TonalButton")
        self.btn_browse.clicked.connect(self._on_browse_output)
        self.btn_open_result = QPushButton("打开目录")
        self.btn_open_result.setObjectName("QuietButton")
        self.btn_open_result.setEnabled(False)
        self.btn_open_result.setMinimumWidth(100)
        self.btn_open_result.clicked.connect(self._on_open_result)

        out_form = QFormLayout()
        out_form.setHorizontalSpacing(10)
        out_form.setVerticalSpacing(8)
        path_row = QHBoxLayout()
        path_row.setSpacing(8)
        path_row.addWidget(self.output_edit, 1)
        path_row.addWidget(self.btn_browse)
        name_row = QHBoxLayout()
        name_row.setSpacing(8)
        name_row.addWidget(self.output_name_edit, 1)
        name_row.addWidget(self.btn_open_result)
        out_form.addRow("保存目录", path_row)
        out_form.addRow("文件命名", name_row)
        output_box.body.addLayout(out_form)

        self.btn_run = QPushButton("开始合并")
        self.btn_run.setObjectName("PrimaryButton")
        self.btn_run.setMinimumHeight(38)
        self.btn_run.clicked.connect(self._on_run)
        output_box.add_action(self.btn_run)

        self.bento_grid = BentoGrid(self)
        self.bento_grid.add_card(self.file_panel, 0, 0, 7, 2)
        self.bento_grid.add_card(mode_box, 0, 7, 5)
        self.bento_grid.add_card(style_box, 1, 7, 5)
        self.bento_grid.add_card(output_box, 2, 0, 12)

        root = QVBoxLayout(self)
        root.setContentsMargins(0, 6, 0, 0)
        root.addWidget(make_scroll_area(self, self.bento_grid), 1)

    # ------------------------------------------------------------------
    # 用户习惯
    # ------------------------------------------------------------------
    def _load_settings(self) -> None:
        settings = user_settings()
        mode = settings.value("merge/mode", MODE_SINGLE_SHEET, type=str)
        self.radio_multi.setChecked(mode == MODE_MULTI_SHEET)
        self.radio_single.setChecked(mode != MODE_MULTI_SHEET)
        self.header_spin.setValue(settings.value("merge/header_row", 1, type=int))
        self.sheet_spin.setValue(settings.value("merge/sheet_index", 1, type=int))
        self.keep_style_check.setChecked(settings.value("merge/keep_style", False, type=bool))
        self.source_check.setChecked(settings.value("merge/add_source", False, type=bool))
        self.source_name_edit.setText(settings.value("merge/source_name", "来源文件名", type=str))
        self.file_panel.recursive_check.setChecked(
            settings.value("merge/recursive", True, type=bool)
        )
        output = settings.value("merge/output_path", "", type=str).strip()
        output_dir = settings.value("merge/output_dir", "", type=str).strip()
        output_name = settings.value("merge/output_name", "", type=str).strip()
        if not output_dir and output:
            output_dir = os.path.dirname(output)  # 迁移旧版“完整输出路径”配置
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
        settings.setValue("merge/header_row", self.header_spin.value())
        settings.setValue("merge/sheet_index", self.sheet_spin.value())
        settings.setValue("merge/keep_style", self.keep_style_check.isChecked())
        settings.setValue("merge/add_source", self.source_check.isChecked())
        settings.setValue("merge/source_name", self.source_name_edit.text())
        settings.setValue("merge/recursive", self.file_panel.recursive_check.isChecked())
        settings.setValue("merge/output_dir", self.output_edit.text().strip())
        settings.setValue("merge/output_name", self.output_name_edit.text().strip())
        settings.setValue("merge/output_path", self._output_path())

    # ------------------------------------------------------------------
    # 交互联动
    # ------------------------------------------------------------------
    def _sync_mode(self) -> None:
        is_single = self.radio_single.isChecked()
        self.source_check.setEnabled(is_single)
        if not is_single:
            self.source_name_edit.setEnabled(False)
        else:
            self._sync_source()
        self._update_engine_label()

    def _sync_source(self) -> None:
        self.source_name_edit.setEnabled(self.radio_single.isChecked() and self.source_check.isChecked())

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
        if self._output_touched or not files:
            return
        folder = os.path.dirname(files[0])
        stamp = datetime.now().strftime("%Y%m%d_%H%M")
        self.output_edit.setText(folder)
        self.output_name_edit.setText(f"合并结果_{stamp}.xlsx")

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
        )

    def _on_run(self) -> None:
        options = self._collect_options()
        if options is None:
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
        self.file_panel.set_controls_enabled(not busy)
        for widget in (
            self.radio_single,
            self.radio_multi,
            self.header_spin,
            self.sheet_spin,
            self.keep_style_check,
            self.source_check,
            self.source_name_edit,
            self.output_edit,
            self.output_name_edit,
            self.btn_browse,
            self.btn_run,
        ):
            widget.setEnabled(not busy)
        self.btn_open_result.setEnabled(not busy and bool(self._last_output))
        if not busy:
            self._sync_mode()
