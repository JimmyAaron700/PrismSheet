# -*- coding: utf-8 -*-
"""ui.rename_tab —— 模块三：批量重命名。

安全闭环（对应需求"强制要求"）：
1. 规则可叠加：前缀 / 后缀 / 查找替换（可选正则）/ 递增序号；
2. 先点「生成预览」→ ``RenamePreviewWorker`` 只读磁盘生成计划；
3. 预览表用 ``QTableWidget`` 三列对比（原名 | 新名 | 状态），冲突项整行标红；
4. 只要存在冲突或错误，「执行重命名」保持禁用并给出提示，**严禁静默覆盖**；
5. 规则或文件列表一旦变化，预览立即失效，必须重新预览。
"""

from __future__ import annotations

import os
from typing import List, Optional

from PySide6.QtCore import QEvent, Qt
from PySide6.QtGui import QBrush, QColor
from PySide6.QtWidgets import (
    QAbstractItemView,
    QCheckBox,
    QComboBox,
    QFormLayout,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QLineEdit,
    QMessageBox,
    QPushButton,
    QSizePolicy,
    QSpinBox,
    QTableWidget,
    QTableWidgetItem,
    QVBoxLayout,
    QWidget,
)

from core.renamer import (
    STATUS_CONFLICT,
    STATUS_ERROR,
    STATUS_OK,
    STATUS_TEXT,
    STATUS_UNCHANGED,
    RenamePlanItem,
    RenameResult,
    RenameRules,
)
from workers.rename_worker import RenameExecuteWorker, RenamePreviewWorker
from workers.runner import TaskRunner

from .settings import user_settings
from .theme import RED, WHITE
from .widgets import BentoCard, BentoGrid, FileListPanel, make_scroll_area


class RenameTab(QWidget):
    """批量重命名页签。"""

    def __init__(self, runner: TaskRunner, parent: Optional[QWidget] = None) -> None:
        super().__init__(parent)
        self.runner = runner
        self._plan: List[RenamePlanItem] = []
        self._build_ui()
        self._load_settings()
        self._invalidate_plan("请先添加文件并生成预览")

    # ------------------------------------------------------------------
    def _build_ui(self) -> None:
        self.setObjectName("WorkspacePage")
        self.file_panel = FileListPanel(
            title="01  待重命名文件",
            subtitle="文件或规则变化后，必须重新生成安全预览",
            excel_only=True,
            hint_text="把文件或整个文件夹拖到这里",
        )
        self.file_panel.list_widget.setMinimumHeight(100)
        self.file_panel.filesChanged.connect(lambda _files: self._invalidate_plan("文件列表已变化，请重新生成预览"))
        self.file_panel.message.connect(self._log)

        self.excel_only_check = QCheckBox("仅筛选 Excel（取消后可处理任意文件）")
        self.excel_only_check.setChecked(True)
        self.excel_only_check.toggled.connect(self.file_panel.set_excel_only)
        self.file_panel.body.addWidget(self.excel_only_check)

        rules_box = BentoCard("02  重命名规则", "前缀、替换与序号可组合叠加", self)
        self.prefix_edit = QLineEdit()
        self.prefix_edit.setPlaceholderText("如：2026_")
        self.suffix_edit = QLineEdit()
        self.suffix_edit.setPlaceholderText("如：_已核对")
        self.find_edit = QLineEdit()
        self.find_edit.setPlaceholderText("要查找的文本")
        self.replace_edit = QLineEdit()
        self.replace_edit.setPlaceholderText("替换为（留空即删除）")
        self.regex_check = QCheckBox("启用正则表达式")

        replace_row = QHBoxLayout()
        replace_row.setSpacing(8)
        replace_row.addWidget(self.find_edit, 1)
        replace_row.addWidget(QLabel("→"))
        replace_row.addWidget(self.replace_edit, 1)
        replace_row.addWidget(self.regex_check)

        self.seq_check = QCheckBox("添加递增序号")
        self.seq_start_spin = QSpinBox()
        self.seq_start_spin.setRange(0, 999999)
        self.seq_start_spin.setValue(1)
        self.seq_digits_spin = QSpinBox()
        self.seq_digits_spin.setRange(1, 10)
        self.seq_digits_spin.setValue(3)
        self.seq_pos_combo = QComboBox()
        self.seq_pos_combo.addItems(["序号在前", "序号在后"])
        self.seq_pos_combo.setToolTip("示例：001_文件名 或 文件名_001")
        self.seq_sep_edit = QLineEdit("_")
        self.seq_sep_edit.setMaximumWidth(60)

        seq_row = QHBoxLayout()
        seq_row.setSpacing(8)
        seq_row.addWidget(self.seq_start_spin)
        seq_row.addWidget(QLabel("起始"))
        seq_row.addWidget(self.seq_digits_spin)
        seq_row.addWidget(QLabel("位数"))
        seq_row.addWidget(self.seq_pos_combo, 1)
        seq_row.addWidget(QLabel("分隔符"))
        seq_row.addWidget(self.seq_sep_edit)

        form = QFormLayout()
        form.setHorizontalSpacing(10)
        form.setVerticalSpacing(8)
        form.addRow("添加前缀", self.prefix_edit)
        form.addRow("添加后缀", self.suffix_edit)
        form.addRow("查找替换", replace_row)
        form.addRow("", self.seq_check)
        form.addRow("序号设置", seq_row)
        rules_box.body.addLayout(form)

        preview_box = BentoCard("03  安全预览", parent=self)
        preview_box.setSizePolicy(QSizePolicy.Preferred, QSizePolicy.Expanding)
        self.table = QTableWidget(0, 3)
        self.table.setObjectName("PreviewTable")
        self.table.setHorizontalHeaderLabels(["原文件名", "新文件名", "状态"])
        self.table.setEditTriggers(QAbstractItemView.NoEditTriggers)
        self.table.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.table.setAlternatingRowColors(False)
        self.table.setMinimumHeight(78)
        self.table.verticalHeader().setVisible(False)
        self.table.viewport().installEventFilter(self)
        header = self.table.horizontalHeader()
        header.setSectionResizeMode(QHeaderView.Interactive)
        header.setMinimumSectionSize(120)
        header.setStretchLastSection(False)
        preview_box.body.addWidget(self.table, 1)

        self.summary_label = QLabel("尚未生成预览")
        self.summary_label.setObjectName("PreviewSummary")
        self.summary_label.setWordWrap(True)
        preview_box.body.addWidget(self.summary_label)

        self.btn_preview = QPushButton("生成预览")
        self.btn_preview.setObjectName("TonalButton")
        self.btn_preview.clicked.connect(self._on_preview)
        self.btn_execute = QPushButton("执行重命名")
        self.btn_execute.setObjectName("PrimaryButton")
        self.btn_execute.setEnabled(False)
        self.btn_execute.clicked.connect(self._on_execute)
        preview_box.add_action(self.btn_preview)
        preview_box.add_action(self.btn_execute)

        self.bento_grid = BentoGrid(self)
        self.bento_grid.add_card(self.file_panel, 0, 0, 5)
        self.bento_grid.add_card(rules_box, 0, 5, 7)
        self.bento_grid.add_card(preview_box, 1, 0, 12)

        root = QVBoxLayout(self)
        root.setContentsMargins(0, 6, 0, 0)
        root.addWidget(make_scroll_area(self, self.bento_grid), 1)

        # 规则变化 → 预览失效；所有信号连接与原实现一致。
        for widget in (
            self.prefix_edit,
            self.suffix_edit,
            self.find_edit,
            self.replace_edit,
            self.seq_sep_edit,
        ):
            widget.textChanged.connect(lambda _t: self._invalidate_plan("规则已修改，请重新生成预览"))
        for widget in (self.regex_check, self.seq_check):
            widget.toggled.connect(lambda _b: self._invalidate_plan("规则已修改，请重新生成预览"))
        for widget in (self.seq_start_spin, self.seq_digits_spin):
            widget.valueChanged.connect(lambda _v: self._invalidate_plan("规则已修改，请重新生成预览"))
        self.seq_pos_combo.currentIndexChanged.connect(
            lambda _i: self._invalidate_plan("规则已修改，请重新生成预览")
        )
        self.seq_check.toggled.connect(self._sync_seq_controls)
        self._sync_seq_controls(self.seq_check.isChecked())

    # ------------------------------------------------------------------
    # 用户习惯
    # ------------------------------------------------------------------
    def _load_settings(self) -> None:
        settings = user_settings()
        self.file_panel.recursive_check.setChecked(settings.value("rename/recursive", True, type=bool))
        self.excel_only_check.setChecked(settings.value("rename/excel_only", True, type=bool))
        self.prefix_edit.setText(settings.value("rename/prefix", "", type=str))
        self.suffix_edit.setText(settings.value("rename/suffix", "", type=str))
        self.find_edit.setText(settings.value("rename/find", "", type=str))
        self.replace_edit.setText(settings.value("rename/replace", "", type=str))
        self.regex_check.setChecked(settings.value("rename/regex", False, type=bool))
        self.seq_check.setChecked(settings.value("rename/add_sequence", False, type=bool))
        self.seq_start_spin.setValue(settings.value("rename/seq_start", 1, type=int))
        self.seq_digits_spin.setValue(settings.value("rename/seq_digits", 3, type=int))
        self.seq_pos_combo.setCurrentIndex(settings.value("rename/seq_position", 0, type=int))
        self.seq_sep_edit.setText(settings.value("rename/seq_separator", "_", type=str))

    def save_settings(self) -> None:
        settings = user_settings()
        settings.setValue("rename/recursive", self.file_panel.recursive_check.isChecked())
        settings.setValue("rename/excel_only", self.excel_only_check.isChecked())
        settings.setValue("rename/prefix", self.prefix_edit.text())
        settings.setValue("rename/suffix", self.suffix_edit.text())
        settings.setValue("rename/find", self.find_edit.text())
        settings.setValue("rename/replace", self.replace_edit.text())
        settings.setValue("rename/regex", self.regex_check.isChecked())
        settings.setValue("rename/add_sequence", self.seq_check.isChecked())
        settings.setValue("rename/seq_start", self.seq_start_spin.value())
        settings.setValue("rename/seq_digits", self.seq_digits_spin.value())
        settings.setValue("rename/seq_position", self.seq_pos_combo.currentIndex())
        settings.setValue("rename/seq_separator", self.seq_sep_edit.text())

    # ------------------------------------------------------------------
    def _log(self, message: str, level: str = "info") -> None:
        self.runner.log(message, level)

    def _sync_seq_controls(self, enabled: bool) -> None:
        for widget in (self.seq_start_spin, self.seq_digits_spin, self.seq_pos_combo, self.seq_sep_edit):
            widget.setEnabled(enabled)

    # ------------------------------------------------------------------
    # 规则收集
    # ------------------------------------------------------------------
    def _collect_rules(self) -> RenameRules:
        return RenameRules(
            prefix=self.prefix_edit.text(),
            suffix=self.suffix_edit.text(),
            find_text=self.find_edit.text(),
            replace_text=self.replace_edit.text(),
            use_regex=self.regex_check.isChecked(),
            add_sequence=self.seq_check.isChecked(),
            seq_start=self.seq_start_spin.value(),
            seq_digits=self.seq_digits_spin.value(),
            seq_position="suffix" if self.seq_pos_combo.currentIndex() == 1 else "prefix",
            seq_separator=self.seq_sep_edit.text(),
        )

    # ------------------------------------------------------------------
    # 预览
    # ------------------------------------------------------------------
    def _set_summary(self, text: str, state: str = "idle") -> None:
        self.summary_label.setText(text)
        self.summary_label.setProperty("state", state)
        self.summary_label.style().unpolish(self.summary_label)
        self.summary_label.style().polish(self.summary_label)

    def _invalidate_plan(self, reason: str) -> None:
        self._plan = []
        self.table.setRowCount(0)
        self.btn_execute.setEnabled(False)
        self._set_summary(reason)

    def _on_preview(self) -> None:
        files = self.file_panel.files()
        if not files:
            QMessageBox.warning(self, "提示", "请先添加需要重命名的文件")
            return

        rules = self._collect_rules()
        self.save_settings()
        worker = RenamePreviewWorker(files, rules)
        started = self.runner.start(worker, on_success=self._on_plan_ready, on_failed=self._on_failed)
        if started:
            self._log(f"正在生成预览：{len(files)} 个文件", "info")

    def _on_plan_ready(self, result: object) -> None:
        plan: List[RenamePlanItem] = list(result or [])
        self._plan = plan
        self._fill_table(plan)

        ok = sum(1 for it in plan if it.status == STATUS_OK)
        unchanged = sum(1 for it in plan if it.status == STATUS_UNCHANGED)
        conflict = sum(1 for it in plan if it.status == STATUS_CONFLICT)
        error = sum(1 for it in plan if it.status == STATUS_ERROR)

        if conflict or error:
            self._set_summary(
                f"共 {len(plan)} 个文件：可执行 {ok}，无变化 {unchanged}，"
                f"冲突 {conflict}，错误 {error} —— 存在冲突/错误，已阻止执行",
                "danger",
            )
            self.btn_execute.setEnabled(False)
        else:
            self._set_summary(
                f"共 {len(plan)} 个文件：可执行 {ok}，无变化 {unchanged}，无冲突，可以执行",
                "success",
            )
            self.btn_execute.setEnabled(ok > 0)

    def _fill_table(self, plan: List[RenamePlanItem]) -> None:
        self.table.setRowCount(len(plan))
        danger_brush = QBrush(QColor(RED))
        white_brush = QBrush(QColor(WHITE))

        for row, item in enumerate(plan):
            cells = [
                QTableWidgetItem(item.old_name),
                QTableWidgetItem(item.new_name),
                QTableWidgetItem(STATUS_TEXT.get(item.status, item.status)),
            ]
            if item.message:
                cells[2].setToolTip(item.message)
                cells[1].setToolTip(item.message)

            is_danger = item.status in (STATUS_CONFLICT, STATUS_ERROR)
            for col, cell in enumerate(cells):
                cell.setTextAlignment(Qt.AlignVCenter | Qt.AlignLeft)
                if is_danger:
                    cell.setBackground(danger_brush)
                    cell.setForeground(white_brush)
                self.table.setItem(row, col, cell)

        self.table.resizeRowsToContents()
        self.table.resizeColumnsToContents()
        self._resize_preview_columns()

    def _resize_preview_columns(self) -> None:
        status_width = max(120, min(180, self.table.columnWidth(2)))
        available = max(360, self.table.viewport().width() - status_width - 8)
        self.table.setColumnWidth(0, max(180, available // 2))
        self.table.setColumnWidth(1, max(180, available - available // 2))
        self.table.setColumnWidth(2, status_width)

    def resizeEvent(self, event) -> None:  # noqa: N802
        super().resizeEvent(event)
        self._resize_preview_columns()

    def eventFilter(self, watched, event) -> bool:  # noqa: N802
        if watched is self.table.viewport() and event.type() == QEvent.Resize:
            self._resize_preview_columns()
        return super().eventFilter(watched, event)

    # ------------------------------------------------------------------
    # 执行
    # ------------------------------------------------------------------
    def _on_execute(self) -> None:
        if not self._plan:
            QMessageBox.warning(self, "提示", "请先生成预览")
            return

        conflicts = [it for it in self._plan if it.status == STATUS_CONFLICT]
        errors = [it for it in self._plan if it.status == STATUS_ERROR]
        if conflicts or errors:
            names = "\n".join(f"· {it.old_name} → {it.new_name}（{it.message}）" for it in (conflicts + errors)[:10])
            more = "\n…" if len(conflicts) + len(errors) > 10 else ""
            QMessageBox.critical(
                self,
                "存在冲突，已阻止执行",
                f"检测到 {len(conflicts)} 个重名冲突、{len(errors)} 个规则错误，"
                f"为避免覆盖已有文件，本次操作已取消。\n\n{names}{more}",
            )
            return

        targets = [it for it in self._plan if it.status == STATUS_OK]
        if not targets:
            QMessageBox.information(self, "提示", "没有需要执行的重命名项")
            return

        answer = QMessageBox.question(
            self,
            "确认执行",
            f"即将重命名 {len(targets)} 个文件，此操作会直接修改磁盘文件名。\n\n是否继续？",
            QMessageBox.Yes | QMessageBox.No,
            QMessageBox.No,
        )
        if answer != QMessageBox.Yes:
            return

        worker = RenameExecuteWorker(self._plan)
        self.runner.start(worker, on_success=self._on_renamed, on_failed=self._on_failed)

    def _on_renamed(self, result: object) -> None:
        assert isinstance(result, RenameResult)
        self._log(result.describe(), "success")
        for name, reason in result.failed:
            self._log(f"    失败：{name}（{reason}）", "error")

        QMessageBox.information(
            self,
            "重命名完成",
            f"{result.describe()}\n\n建议刷新资源管理器查看结果。",
        )
        # 执行后磁盘上的文件名已经变化：把列表刷新为新路径。
        # 否则列表里仍是旧路径，下一次"生成预览"会直接报"文件不存在"
        refreshed = []
        for item in self._plan:
            path = item.target_path if item.status == STATUS_OK else item.path
            if os.path.exists(path):
                refreshed.append(path)
        self._plan = []
        self.file_panel.set_files(refreshed)  # 会触发 filesChanged → 预览失效
        self._invalidate_plan("重命名已完成，文件列表已更新，可重新生成预览")

    def _on_failed(self, message: str) -> None:
        QMessageBox.critical(self, "重命名失败", message)

    # ------------------------------------------------------------------
    def set_busy(self, busy: bool) -> None:
        self.file_panel.set_controls_enabled(not busy)
        for widget in (
            self.excel_only_check,
            self.prefix_edit,
            self.suffix_edit,
            self.find_edit,
            self.replace_edit,
            self.regex_check,
            self.seq_check,
            self.btn_preview,
        ):
            widget.setEnabled(not busy)

        if busy:
            self.btn_execute.setEnabled(False)
        else:
            self._sync_seq_controls(self.seq_check.isChecked())
            self.btn_execute.setEnabled(
                bool(self._plan)
                and not any(it.status in (STATUS_CONFLICT, STATUS_ERROR) for it in self._plan)
                and any(it.status == STATUS_OK for it in self._plan)
            )
