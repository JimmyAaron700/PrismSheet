"""两表比对工作区。"""
from __future__ import annotations

import os

from PySide6.QtCore import Qt, QTimer
from PySide6.QtWidgets import (
    QComboBox, QFileDialog, QHBoxLayout, QLabel, QLineEdit, QListWidget,
    QListWidgetItem, QMessageBox, QSpinBox,
)

from core.common import collect_files
from core.comparer import CompareOptions, CompareResult, TableSource
from workers.compare_worker import CompareWorker, HeaderWorker
from workers.split_worker import SheetScanWorker
from .drop_list import SingleFilePicker
from .motion import MaterialButton
from .page import WorkspacePage
from .widgets import BentoCard, open_output_location


class _SourceCard(BentoCard):
    """每侧单独追踪扫描代次，避免旧文件或旧表头行结果回填。"""

    def __init__(self, page, title):
        super().__init__(title, parent=page)
        self.page = page
        self.columns = ()
        self.generation = 0
        self.picker = SingleFilePicker(title)
        self.body.addWidget(self.picker)
        self.sheet = QComboBox()
        self.sheet.setMinimumContentsLength(6)
        self.sheet.setSizeAdjustPolicy(QComboBox.AdjustToMinimumContentsLengthWithIcon)
        self.header = QSpinBox()
        self.header.setRange(1, 9999)
        self.header.setKeyboardTracking(False)
        row = QHBoxLayout()
        row.addWidget(QLabel("工作表"))
        row.addWidget(self.sheet, 1)
        row.addWidget(QLabel("表头行"))
        row.addWidget(self.header)
        self.body.addLayout(row)
        self.status = QLabel("请选择工作簿")
        self.status.setObjectName("InfoBadge")
        self.add_action(self.status)
        self.timer = QTimer(self)
        self.timer.setSingleShot(True)
        self.timer.timeout.connect(self._scan_header)
        self.picker.fileChanged.connect(self._load)
        self.picker.rejectedPaths.connect(lambda _: page._log("每侧只接收一个 Excel 文件，已忽略其他输入", "warn"))
        self.sheet.currentIndexChanged.connect(self._schedule)
        self.header.valueChanged.connect(self._schedule)

    def source(self):
        return TableSource(self.picker.file_path, self.sheet.currentText(), self.header.value(), self.columns or None)

    def _reset(self):
        self.timer.stop()
        self.generation += 1
        self.columns = ()
        self.page.refresh_fields()
        self.status.setText("读取中…" if self.picker.file_path else "请选择工作簿")
        self.status.setToolTip("")

    def _load(self, path):
        self.sheet.blockSignals(True)
        self.sheet.clear()
        self.sheet.blockSignals(False)
        self._reset()
        if path:
            self._start(SheetScanWorker(path), self._show_sheets)

    def _start(self, worker, callback):
        generation = self.generation
        self.page.scan_runner.start(
            worker, chain=True,
            on_success=lambda data: callback(data) if generation == self.generation else None,
            on_failed=lambda msg: self._failed(msg) if generation == self.generation else None,
        )

    def _failed(self, message):
        self.status.setText("读取失败 · 查看日志")
        self.status.setToolTip(message)
        self.page._log(message, "error")

    def _show_sheets(self, names):
        if not names:
            self._failed("工作簿中无可用工作表")
            return
        self.sheet.addItems(names)

    def _schedule(self):
        if self.sheet.currentText():
            self._reset()
            self.timer.start(150)

    def _scan_header(self):
        self._start(HeaderWorker(self.source()), self._show_columns)

    def _show_columns(self, columns):
        self.columns = columns
        self.status.setText(f"{len(columns)} 列")
        self.page.refresh_fields()


def _checked(widget):
    return tuple(item.text() for i in range(widget.count())
                 if (item := widget.item(i)).checkState() == Qt.Checked)


def _fill(widget, names, selected):
    widget.blockSignals(True)
    widget.clear()
    for name in names:
        item = QListWidgetItem(name)
        item.setToolTip(name)
        item.setCheckState(Qt.Checked if name in selected else Qt.Unchecked)
        widget.addItem(item)
    widget.blockSignals(False)


class CompareTab(WorkspacePage):
    def __init__(self, runner, parent=None):
        super().__init__(runner, parent)
        self.last_path = ""
        self.old = _SourceCard(self, "01  原表")
        self.new = _SourceCard(self, "02  新表")
        keys = BentoCard("03  关键字段", "勾选一列或多列匹配记录，重复键和空键单独列出")
        fields = BentoCard("04  比对字段", "默认检查其余同名列，清空后仅比对增删")
        self.keys = QListWidget()
        self.fields = QListWidget()
        for card, widget, label in ((keys, self.keys, "关键字段"), (fields, self.fields, "比对字段")):
            widget.setAccessibleName(label)
            widget.setMinimumHeight(85)
            card.body.addWidget(widget)
        for label, state in (("全选", Qt.Checked), ("清空", Qt.Unchecked)):
            button = MaterialButton(label)
            button.setObjectName("ChipButton")
            button.clicked.connect(lambda _, s=state: self._check_all(s))
            fields.add_action(button)
        self.keys.itemChanged.connect(self._keys_changed)
        self.fields.itemChanged.connect(self._summary)
        output = BentoCard("05  输出报告")
        self.status = QLabel("选择两张表后勾选关键字段")
        self.status.setObjectName("InfoBadge")
        output.add_action(self.status)
        self.open_button = MaterialButton("打开目录")
        self.open_button.setEnabled(False)
        self.open_button.clicked.connect(self._open)
        output.add_action(self.open_button)
        self.run_button = MaterialButton("开始比对")
        self.run_button.setObjectName("PrimaryButton")
        self.run_button.clicked.connect(self._run)
        output.add_action(self.run_button)
        row = QHBoxLayout()
        row.addWidget(QLabel("输出目录"))
        self.directory = QLineEdit()
        self.directory.setPlaceholderText("默认保存到新表所在目录，文件名为 两表比对.xlsx")
        row.addWidget(self.directory, 1)
        browse = MaterialButton("选择…")
        browse.clicked.connect(self._browse)
        row.addWidget(browse)
        output.body.addLayout(row)
        for i, card in enumerate((self.old, self.new, keys, fields)):
            self.bento_grid.add_card(card, i // 2, i % 2 * 6, 6)
        self.bento_grid.add_card(output, 2, 0, 12)
        self._mount_grid()
        self.refresh_fields()

    def shutdown_scans(self, msecs=3000):
        for card in (self.old, self.new):
            card.timer.stop()
            card.generation += 1
        return super().shutdown_scans(msecs)

    def receive_paths(self, paths):
        files = collect_files(paths, recursive=True, excel_only=True)
        if len(files) == 2:
            self.old.picker.set_file(files[0])
            self.new.picker.set_file(files[1])
        elif len(files) == 1:
            target = self.new if self.old.picker.file_path else self.old
            target.picker.set_file(files[0])
        else:
            self._log("请粘贴一个或两个 Excel 文件", "warn")

    def refresh_fields(self):
        new = set(self.new.columns)
        common = [c for c in self.old.columns if c in new]
        _fill(self.keys, common, set())
        _fill(self.fields, common, set(common))
        self._summary()

    def _keys_changed(self):
        keys = set(_checked(self.keys))
        self.fields.blockSignals(True)
        for i in range(self.fields.count()):
            item = self.fields.item(i)
            item.setHidden(item.text() in keys)
        self.fields.blockSignals(False)
        self._summary()

    def _check_all(self, state):
        self.fields.blockSignals(True)
        for i in range(self.fields.count()):
            item = self.fields.item(i)
            if not item.isHidden():
                item.setCheckState(state)
        self.fields.blockSignals(False)
        self._summary()

    def _options(self):
        keys = _checked(self.keys)
        excluded = set(keys)
        fields = tuple(c for c in _checked(self.fields) if c not in excluded)
        directory = self.directory.text().strip() or os.path.dirname(self.new.picker.file_path)
        return CompareOptions(self.old.source(), self.new.source(), keys, directory, fields)

    def _summary(self):
        options = self._options()
        if options.keys:
            text = f"关键字段 {len(options.keys)} · 比对字段 {len(options.fields)}"
        elif self.keys.count():
            text = f"共 {self.keys.count()} 个同名列，请勾选关键字段"
        elif self.old.columns and self.new.columns:
            text = "未找到同名列，请核对表头行"
        else:
            text = "选择两张表后勾选关键字段"
        self.status.setText(text)
        self.run_button.setEnabled(bool(options.keys))

    def _browse(self):
        path = QFileDialog.getExistingDirectory(self, "选择报告目录", self._options().output_dir)
        if path:
            self.directory.setText(path)

    def _run(self):
        self.runner.start(CompareWorker(self._options()), on_success=self._success,
                          on_failed=lambda msg: QMessageBox.critical(self, "比对失败", msg))

    def _success(self, result: CompareResult):
        self.last_path = result.path
        self.open_button.setEnabled(True)
        QMessageBox.information(self, "比对完成", f"{result.describe()}\n\n报告位置：{result.path}")

    def _open(self):
        try:
            open_output_location(self.last_path)
        except OSError as exc:
            QMessageBox.warning(self, "无法打开目录", str(exc))
