# -*- coding: utf-8 -*-
"""ui.rename_tab —— 模块三：批量重命名。

安全闭环（对应需求"强制要求"）：
1. 规则可叠加：查找替换（可选正则）/ 大小写转换 / 前缀 / 后缀 / 递增序号；
2. 提供快捷规则筹码（+今日日期、+年月、去空格、清空）与可选「实时预览」（260ms 防抖）；
3. 预览表用 ``QTableWidget`` 三列对比（原名 | 新名 | 状态），冲突项整行标红；
4. 只要存在冲突或错误，「执行重命名」保持禁用并给出提示，**严禁静默覆盖**；
5. 执行成功后支持「撤销上次」，经冲突校验与两阶段重命名安全还原。
"""

from __future__ import annotations

import os
from datetime import datetime
from typing import List, Optional

from PySide6.QtCore import QEvent, QTimer, Qt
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
    QSizePolicy,
    QSpinBox,
    QTableWidget,
    QTableWidgetItem,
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
    build_undo_plan,
)
from workers.rename_worker import RenameExecuteWorker, RenamePreviewWorker
from workers.runner import TaskRunner

from .motion import MaterialButton
from .settings import user_settings
from .theme import RED, WHITE
from .page import WorkspacePage
from .widgets import BentoCard, FileListPanel

_CASE_ITEMS = (
    ("保持原样", "keep"),
    ("全部小写", "lower"),
    ("全部大写", "upper"),
)


class RenameTab(WorkspacePage):
    """批量重命名页签。"""

    def __init__(self, runner: TaskRunner, parent: Optional[QWidget] = None) -> None:
        super().__init__(runner, parent)
        self._plan: List[RenamePlanItem] = []
        self._last_executed_items: List[RenamePlanItem] = []

        self._live_timer = QTimer(self)
        self._live_timer.setSingleShot(True)
        self._live_timer.setInterval(260)
        self._live_timer.timeout.connect(self._on_live_preview_timeout)

        self._build_ui()
        self._load_settings()
        self._invalidate_plan("请先添加文件并生成预览")

    # ------------------------------------------------------------------
    def shutdown_scans(self, msecs: int = 3000) -> bool:
        self._live_timer.stop()
        return super().shutdown_scans(msecs)

    def receive_paths(self, paths: List[str]) -> None:
        self.file_panel.add_paths(paths)

    def _build_ui(self) -> None:
        self.file_panel = FileListPanel(
            title="01  待重命名文件",
            subtitle="支持排序/上移下移以精确控制递增序号",
            excel_only=True,
            hint_text="把文件或整个文件夹拖到这里（支持 Ctrl+V 粘贴）",
        )
        self.file_panel.list_widget.setMinimumHeight(88)
        self.file_panel.filesChanged.connect(
            lambda _files: self._invalidate_plan("文件列表已变化，请重新生成预览")
        )
        self.file_panel.message.connect(self._log)

        self.excel_only_check = QCheckBox("仅筛选 Excel（取消后可处理任意文件）")
        self.excel_only_check.setChecked(True)
        self.excel_only_check.toggled.connect(self.file_panel.set_excel_only)
        self.file_panel.body.addWidget(self.excel_only_check)

        rules_box = BentoCard("02  重命名规则", "前缀、替换、大小写与序号可组合叠加", self)
        self.live_preview_check = QCheckBox("实时预览")
        self.live_preview_check.setToolTip("开启后修改规则或列表时自动刷新预览结果（正则报错仅在摘要提示）")
        rules_box.add_action(self.live_preview_check)

        self.prefix_edit = QLineEdit()
        self.prefix_edit.setPlaceholderText("前缀，如：2026_")
        self.suffix_edit = QLineEdit()
        self.suffix_edit.setPlaceholderText("后缀，如：_已核对")
        self.case_combo = QComboBox()
        for label, val in _CASE_ITEMS:
            self.case_combo.addItem(label, val)

        affix_row = QHBoxLayout()
        affix_row.setSpacing(6)
        affix_row.addWidget(self.prefix_edit, 1)
        affix_row.addWidget(QLabel("后缀"))
        affix_row.addWidget(self.suffix_edit, 1)
        affix_row.addWidget(QLabel("大小写"))
        affix_row.addWidget(self.case_combo)

        self.find_edit = QLineEdit()
        self.find_edit.setPlaceholderText("要查找的文本")
        self.replace_edit = QLineEdit()
        self.replace_edit.setPlaceholderText("替换为（留空即删除）")
        self.regex_check = QCheckBox("启用正则")

        replace_row = QHBoxLayout()
        replace_row.setSpacing(6)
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
        self.seq_sep_edit.setMaximumWidth(48)

        seq_row = QHBoxLayout()
        seq_row.setSpacing(6)
        seq_row.addWidget(self.seq_check)
        seq_row.addWidget(self.seq_start_spin)
        seq_row.addWidget(QLabel("起始"))
        seq_row.addWidget(self.seq_digits_spin)
        seq_row.addWidget(QLabel("位数"))
        seq_row.addWidget(self.seq_pos_combo, 1)
        seq_row.addWidget(QLabel("分隔"))
        seq_row.addWidget(self.seq_sep_edit)

        self.chip_today = MaterialButton("+今日日期")
        self.chip_today.setObjectName("ChipButton")
        self.chip_today.clicked.connect(lambda: self._apply_quick_rule("today"))
        self.chip_ym = MaterialButton("+年月")
        self.chip_ym.setObjectName("ChipButton")
        self.chip_ym.clicked.connect(lambda: self._apply_quick_rule("ym"))
        self.chip_trim_space = MaterialButton("去空格")
        self.chip_trim_space.setObjectName("ChipButton")
        self.chip_trim_space.clicked.connect(lambda: self._apply_quick_rule("trim_space"))
        self.chip_reset = MaterialButton("清空规则")
        self.chip_reset.setObjectName("ChipButton")
        self.chip_reset.clicked.connect(lambda: self._apply_quick_rule("reset"))

        chip_row = QHBoxLayout()
        chip_row.setSpacing(6)
        chip_row.addWidget(self.chip_today)
        chip_row.addWidget(self.chip_ym)
        chip_row.addWidget(self.chip_trim_space)
        chip_row.addWidget(self.chip_reset)
        chip_row.addStretch(1)

        form = QFormLayout()
        form.setHorizontalSpacing(10)
        form.setVerticalSpacing(7)
        form.addRow("添加前缀", affix_row)
        form.addRow("查找替换", replace_row)
        form.addRow("序号设置", seq_row)
        form.addRow("快捷规则", chip_row)
        rules_box.body.addLayout(form)

        preview_box = BentoCard("03  安全预览", parent=self)
        preview_box.setSizePolicy(QSizePolicy.Preferred, QSizePolicy.Expanding)
        self.table = QTableWidget(0, 3)
        self.table.setObjectName("PreviewTable")
        self.table.setHorizontalHeaderLabels(["原文件名", "新文件名", "状态"])
        self.table.setEditTriggers(QAbstractItemView.NoEditTriggers)
        self.table.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.table.setAlternatingRowColors(False)
        self.table.setMinimumHeight(80)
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

        self.btn_undo = MaterialButton("撤销上次")
        self.btn_undo.setObjectName("QuietButton")
        self.btn_undo.setEnabled(False)
        self.btn_undo.setToolTip("安全还原上一次成功执行的批量重命名")
        self.btn_undo.clicked.connect(self._on_undo)

        self.btn_preview = MaterialButton("生成预览")
        self.btn_preview.setObjectName("TonalButton")
        self.btn_preview.clicked.connect(self._on_preview)

        self.btn_execute = MaterialButton("执行重命名")
        self.btn_execute.setObjectName("PrimaryButton")
        self.btn_execute.setEnabled(False)
        self.btn_execute.clicked.connect(self._on_execute)

        preview_box.add_action(self.btn_undo)
        preview_box.add_action(self.btn_preview)
        preview_box.add_action(self.btn_execute)

        self.bento_grid.add_card(self.file_panel, 0, 0, 5)
        self.bento_grid.add_card(rules_box, 0, 5, 7)
        self.bento_grid.add_card(preview_box, 1, 0, 12)

        self._mount_grid()

        # 规则变化 → 预览失效（开启实时预览时自动防抖重算）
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
        self.case_combo.currentIndexChanged.connect(
            lambda _i: self._invalidate_plan("规则已修改，请重新生成预览")
        )
        self.live_preview_check.toggled.connect(self._on_live_preview_toggled)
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
        case_mode = settings.value("rename/case_mode", "keep", type=str)
        idx = self.case_combo.findData(case_mode)
        if idx >= 0:
            self.case_combo.setCurrentIndex(idx)
        self.live_preview_check.setChecked(settings.value("rename/live_preview", False, type=bool))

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
        settings.setValue("rename/case_mode", self.case_combo.currentData())
        settings.setValue("rename/live_preview", self.live_preview_check.isChecked())

    # ------------------------------------------------------------------
    def _sync_seq_controls(self, enabled: bool) -> None:
        for widget in (self.seq_start_spin, self.seq_digits_spin, self.seq_pos_combo, self.seq_sep_edit):
            widget.setEnabled(enabled and not self._busy)

    def _apply_quick_rule(self, kind: str) -> None:
        if kind == "today":
            self.prefix_edit.setText(f"{datetime.now().strftime('%Y%m%d')}_")
        elif kind == "ym":
            self.prefix_edit.setText(f"{datetime.now().strftime('%Y-%m')}_")
        elif kind == "trim_space":
            self.regex_check.setChecked(True)
            self.find_edit.setText(r"\s+")
            self.replace_edit.setText("")
        elif kind == "reset":
            self.prefix_edit.clear()
            self.suffix_edit.clear()
            self.find_edit.clear()
            self.replace_edit.clear()
            self.regex_check.setChecked(False)
            self.seq_check.setChecked(False)
            self.case_combo.setCurrentIndex(0)

    def _on_live_preview_toggled(self, checked: bool) -> None:
        if checked and self.file_panel.files() and not self._busy:
            self._live_timer.start()
        elif not checked:
            self._live_timer.stop()

    def _on_live_preview_timeout(self) -> None:
        if not self.live_preview_check.isChecked() or self._busy:
            return
        files = self.file_panel.files()
        if not files:
            return
        self._start_preview(files, silent_error=True)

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
            case_mode=str(self.case_combo.currentData() or "keep"),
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
        if self.live_preview_check.isChecked() and self.file_panel.files() and not self._busy:
            self._live_timer.start()

    def _on_preview(self) -> None:
        self._live_timer.stop()
        files = self.file_panel.files()
        if not files:
            QMessageBox.warning(self, "提示", "请先添加需要重命名的文件")
            return
        self._start_preview(files, silent_error=False)

    def _start_preview(self, files: List[str], *, silent_error: bool) -> None:
        rules = self._collect_rules()
        self.save_settings()
        worker = RenamePreviewWorker(files, rules)
        started = self.runner.start(
            worker,
            on_success=self._on_plan_ready,
            on_failed=(self._on_live_preview_failed if silent_error else self._on_failed),
        )
        if started and not silent_error:
            self._log(f"正在生成预览：{len(files)} 个文件", "info")

    def _on_live_preview_failed(self, message: str) -> None:
        self._plan = []
        self.table.setRowCount(0)
        self.btn_execute.setEnabled(False)
        self._set_summary(f"规则有误：{message}", "danger")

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
    # 执行与撤销
    # ------------------------------------------------------------------
    def _on_execute(self) -> None:
        if not self._plan:
            QMessageBox.warning(self, "提示", "请先生成预览")
            return

        conflicts = [it for it in self._plan if it.status == STATUS_CONFLICT]
        errors = [it for it in self._plan if it.status == STATUS_ERROR]
        if conflicts or errors:
            names = "\n".join(
                f"· {it.old_name} → {it.new_name}（{it.message}）" for it in (conflicts + errors)[:10]
            )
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
            self.file_panel.filter_notice() + f"即将重命名 {len(targets)} 个文件，此操作会直接修改磁盘文件名。\n\n是否继续？",
            QMessageBox.Yes | QMessageBox.No,
            QMessageBox.No,
        )
        if answer != QMessageBox.Yes:
            return

        executed_snapshot = list(self._plan)
        worker = RenameExecuteWorker(executed_snapshot)
        self.runner.start(
            worker,
            on_success=lambda res, snap=executed_snapshot: self._on_renamed(res, snap),
            on_failed=self._on_failed,
        )

    def _on_renamed(self, result: object, executed_snapshot: List[RenamePlanItem]) -> None:
        assert isinstance(result, RenameResult)
        self._log(result.describe(), "success")
        for name, reason in result.failed:
            self._log(f"    失败：{name}（{reason}）", "error")

        QMessageBox.information(
            self,
            "重命名完成",
            f"{result.describe()}\n\n建议刷新资源管理器查看结果。",
        )

        if result.renamed > 0 and not result.failed:
            self._last_executed_items = [it for it in executed_snapshot if it.status == STATUS_OK]
        else:
            self._last_executed_items = []
        self.btn_undo.setEnabled(bool(self._last_executed_items))

        refreshed = []
        for item in executed_snapshot:
            path = item.target_path if item.status == STATUS_OK else item.path
            if os.path.exists(path):
                refreshed.append(path)
        self._plan = []
        self.file_panel.set_files(refreshed)
        self._live_timer.stop()
        self._invalidate_plan("重命名已完成，文件列表已更新，可重新生成预览")
        self._live_timer.stop()

    def _on_undo(self) -> None:
        if not self._last_executed_items:
            return
        try:
            undo_plan = build_undo_plan(self._last_executed_items)
        except Exception as exc:  # noqa: BLE001
            QMessageBox.critical(self, "无法撤销", str(exc))
            return

        conflicts = [it for it in undo_plan if it.status != STATUS_OK]
        if conflicts:
            QMessageBox.critical(
                self,
                "无法撤销",
                "部分原文件名已被占用或存在冲突，已阻止撤销以防覆盖：\n"
                + "\n".join(f"· {it.old_name} → {it.new_name}（{it.message}）" for it in conflicts[:5]),
            )
            return

        answer = QMessageBox.question(
            self,
            "撤销上次重命名",
            f"即将把 {len(undo_plan)} 个文件还原为重命名前的名称，是否继续？",
            QMessageBox.Yes | QMessageBox.No,
            QMessageBox.No,
        )
        if answer != QMessageBox.Yes:
            return

        worker = RenameExecuteWorker(undo_plan)
        self.runner.start(
            worker,
            on_success=lambda res, snap=undo_plan: self._on_undone(res, snap),
            on_failed=self._on_failed,
        )

    def _on_undone(self, result: object, undo_plan: List[RenamePlanItem]) -> None:
        assert isinstance(result, RenameResult)
        self._log(f"已撤销上次重命名：{result.describe()}", "success")
        self._last_executed_items = []
        self.btn_undo.setEnabled(False)
        # 撤销只更新仍在列表中的路径，保留未改名项、后来添加的项和当前顺序。
        mapping = {os.path.normcase(it.path): it.target_path for it in undo_plan}
        restored = [mapping.get(os.path.normcase(path), path) for path in self.file_panel.files()]
        self.file_panel.set_files(restored)
        self._live_timer.stop()
        self._invalidate_plan("已撤销上次重命名并刷新文件列表")
        self._live_timer.stop()

    def _on_failed(self, message: str) -> None:
        QMessageBox.critical(self, "重命名失败", message)

    # ------------------------------------------------------------------
    def set_busy(self, busy: bool) -> None:
        self._busy = busy
        if busy:
            self._live_timer.stop()
        self.file_panel.set_controls_enabled(not busy)
        for widget in (
            self.excel_only_check,
            self.live_preview_check,
            self.prefix_edit,
            self.suffix_edit,
            self.case_combo,
            self.find_edit,
            self.replace_edit,
            self.regex_check,
            self.seq_check,
            self.chip_today,
            self.chip_ym,
            self.chip_trim_space,
            self.chip_reset,
            self.btn_preview,
        ):
            widget.setEnabled(not busy)

        if busy:
            self.btn_execute.setEnabled(False)
            self.btn_undo.setEnabled(False)
            self._sync_seq_controls(False)
        else:
            self._sync_seq_controls(self.seq_check.isChecked())
            self.btn_undo.setEnabled(bool(self._last_executed_items))
            self.btn_execute.setEnabled(
                bool(self._plan)
                and not any(it.status in (STATUS_CONFLICT, STATUS_ERROR) for it in self._plan)
                and any(it.status == STATUS_OK for it in self._plan)
            )
