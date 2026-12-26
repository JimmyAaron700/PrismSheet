"""数据整理工作区以及同名字段的规则预览。"""
from __future__ import annotations

from pathlib import Path

from openpyxl.utils import get_column_letter
from PySide6.QtCore import Qt, QTimer
from PySide6.QtWidgets import (
    QCheckBox, QComboBox, QDialog, QFileDialog, QFormLayout, QHBoxLayout, QHeaderView,
    QLabel, QLineEdit, QMessageBox, QSpinBox, QTableWidget, QTableWidgetItem, QVBoxLayout,
)

from core.clean_rules import (
    DATES, LINES, NUMBERS, SPACES, TYPES, Rule, Settings, convert, effective_type,
)
from workers.clean_worker import CleanScanWorker, CleanWorker, CommonSheetsWorker
from .motion import MaterialButton
from .page import WorkspacePage
from .settings import user_settings
from .widgets import BentoCard, FileListPanel, open_output_location


def _combo(options):
    combo = QComboBox()
    for key, label in options.items():
        combo.addItem(label, key)
    return combo


def _line(*items):
    row = QHBoxLayout()
    for item in items:
        if item is None:
            row.addStretch(1)
        elif isinstance(item, str):
            row.addWidget(QLabel(item))
        else:
            row.addWidget(item)
    return row


def _button(label, slot, style="TonalButton"):
    button = MaterialButton(label)
    button.setObjectName(style)
    button.clicked.connect(slot)
    return button


def _show(value):
    if value is None:
        return "（空）"
    return str(value).replace("\r\n", "\n").replace("\r", "↵").replace("\n", "↵").replace(
        "\t", "[Tab]").replace(" ", "·").replace("\u3000", "□").replace("\u200b", "[零宽]")


class ColumnDialog(QDialog):
    def __init__(self, page):
        super().__init__(page)
        self.setWindowTitle("按列调整与预览")
        self.resize(850, 520)
        self.settings = page.options()
        self.rules = dict(page.rules)
        self.groups = {}
        for file in page.plans:
            for sheet in file.sheets:
                for c, key in sheet.fields.items():
                    label = f"{Path(file.path).name} · {sheet.title} · 第 {sheet.header} 行表头 · {get_column_letter(c)} 列"
                    self.groups.setdefault(key, []).append((label, sheet.profiles[c]))
        self.keys = list(self.groups)
        root = QVBoxLayout(self)
        root.setContentsMargins(18, 18, 18, 18)
        root.addWidget(QLabel("选择左侧字段查看样例。手动规则适用于本批同名列，自动识别会逐表判断。"))
        body = QHBoxLayout()
        root.addLayout(body, 1)
        self.table = QTableWidget(len(self.keys), 2)
        self.table.setHorizontalHeaderLabels(["字段", "处理方式"])
        self.table.setSelectionBehavior(QTableWidget.SelectRows)
        self.table.setSelectionMode(QTableWidget.SingleSelection)
        self.table.setEditTriggers(QTableWidget.NoEditTriggers)
        self.table.verticalHeader().hide()
        self.table.horizontalHeader().setSectionResizeMode(0, QHeaderView.Stretch)
        self.table.setColumnWidth(1, 136)
        self.table.setMinimumWidth(310)
        body.addWidget(self.table, 1)
        card = BentoCard("本列规则")
        card.setMinimumWidth(370)
        body.addWidget(card, 1)
        self.reset = _button("跟随全局", self._reset, "ChipButton")
        card.add_action(self.reset)
        self.space, self.line, self.kind = _combo(SPACES), _combo(LINES), _combo(TYPES)
        self.invisible = QCheckBox("清除制表符及零宽空格")
        self.source = QComboBox()
        self.source.setSizeAdjustPolicy(QComboBox.AdjustToMinimumContentsLengthWithIcon)
        self.source.setMinimumContentsLength(8)
        form = QFormLayout()
        form.addRow("空格", self.space)
        form.addRow("换行", self.line)
        form.addRow("转换", self.kind)
        form.addRow("", self.invisible)
        form.addRow("查看样表", self.source)
        card.body.addLayout(form)
        self.summary = QLabel()
        self.summary.setWordWrap(True)
        self.summary.setObjectName("CardSubtitle")
        card.body.addWidget(self.summary)
        self.before, self.after = QLineEdit(), QLineEdit()
        for label, widget in (("整理前", self.before), ("整理后", self.after)):
            widget.setReadOnly(True)
            card.body.addLayout(_line(label, widget))
        card.body.addWidget(QLabel("· 空格    □ 全角空格    [Tab] 制表符    ↵ 换行"))
        card.body.addStretch()
        root.addLayout(_line(_button("全部恢复默认", self._reset_all, "QuietButton"), None,
                             _button("取消", self.reject), _button("应用调整", self.accept, "PrimaryButton")))
        self.loading = False
        for combo in (self.space, self.line, self.kind):
            combo.currentIndexChanged.connect(self._change)
        self.invisible.toggled.connect(self._change)
        self.source.currentIndexChanged.connect(self._preview)
        for row, (name, c) in enumerate(self.keys):
            label = (name or "无表头") + (f" [{get_column_letter(c)}]" if c else "")
            item = QTableWidgetItem(label)
            item.setToolTip(label)
            self.table.setItem(row, 0, item)
            self._summary(row)
        self.table.currentCellChanged.connect(self._select)
        self.table.setCurrentCell(0, 0)

    def _summary(self, row):
        key = self.keys[row]
        rule = self.rules.get(key, self.settings.default)
        kinds = {effective_type(p, rule, self.settings) for _, p in self.groups[key]}
        label = TYPES[kinds.pop()] if len(kinds) == 1 else "逐表识别"
        self.table.setItem(row, 1, QTableWidgetItem(("自定 · " if key in self.rules else "") + label))

    def _select(self):
        self.loading = True
        key = self.keys[self.table.currentRow()]
        rule = self.rules.get(key, self.settings.default)
        for combo, value in ((self.space, rule.space), (self.line, rule.line), (self.kind, rule.kind)):
            combo.setCurrentIndex(combo.findData(value))
        self.invisible.setChecked(rule.invisible)
        self.source.clear()
        self.source.addItems([label for label, _ in self.groups[key]])
        self.loading = False
        self._preview()

    def _change(self):
        if self.loading:
            return
        row = self.table.currentRow()
        self.rules[self.keys[row]] = Rule(self.space.currentData(), self.line.currentData(),
                                          self.invisible.isChecked(), self.kind.currentData())
        self._summary(row)
        self._preview()

    def _preview(self):
        if self.loading or self.source.currentIndex() < 0:
            return
        key = self.keys[self.table.currentRow()]
        rule = self.rules.get(key, self.settings.default)
        label, p = self.groups[key][self.source.currentIndex()]
        self.source.setToolTip(label)
        kind = effective_type(p, rule, self.settings)
        value, fmt, failed = convert(p.sample, rule, kind, self.settings)
        info = "样例无法转换，保留原值" if failed else TYPES[kind]
        if rule.kind in ("number", "date") and kind == "keep":
            info = "全局已关闭此类转换"
        self.summary.setText(f"{info} · 非空 {p.count} 格 · 含空白 {p.whitespace} 格 · 换行 {p.breaks} 格")
        self.before.setText(_show(p.sample))
        if fmt and kind == "date":
            rendered = value.strftime("%Y-%m-%d %H:%M:%S" if "hh" in fmt else "%Y-%m-%d")
            if fmt.startswith("yyyy/m/"):
                rendered = f"{value.year}/{value.month}/{value.day}" + rendered[10:]
            elif fmt.startswith("yyyy年"):
                rendered = f"{value.year}年{value.month}月{value.day}日" + rendered[10:]
            elif fmt.startswith(("yyyy/", "yyyy.")):
                rendered = rendered.replace("-", fmt[4])
        elif fmt and kind == "number" and fmt != "General":
            rendered = format(value, {"0": ".0f", "0.00": ".2f", "#,##0.00": ",.2f"}[fmt])
        else:
            rendered = _show(value)
        self.after.setText(rendered)
        for edit in (self.before, self.after):
            edit.setCursorPosition(0)

    def _reset(self):
        row = self.table.currentRow()
        self.rules.pop(self.keys[row], None)
        self._summary(row)
        self._select()

    def _reset_all(self):
        self.rules.clear()
        for row in range(len(self.keys)):
            self._summary(row)
        self._select()


class CleanTab(WorkspacePage):
    def __init__(self, runner, parent=None):
        super().__init__(runner, parent)
        self.plans, self.rules = [], {}
        self.generation = 0
        self.last_path = ""
        self.file_panel = FileListPanel("01  待整理文件")
        self.file_panel.message.connect(self._log)
        self.sheet = _combo({0: "第一张工作表", None: "全部工作表"})
        self.sheet.setSizeAdjustPolicy(QComboBox.AdjustToMinimumContentsLengthWithIcon)
        self.sheet.setMinimumContentsLength(10)
        self.header = QSpinBox()
        self.header.setRange(0, 9999)
        self.header.setSpecialValueText("自动")
        self.header.setKeyboardTracking(False)
        self.file_panel.body.addLayout(_line("工作表", self.sheet, None, "表头行", self.header))
        card = BentoCard("02  整理规则")
        self.edit = _button("按列调整与预览", self._edit)
        card.add_action(self.edit)
        self.space, self.line = _combo(SPACES), _combo(LINES)
        card.body.addLayout(_line("空格", self.space, None, "换行", self.line))
        self.invisible = QCheckBox("清除制表符及零宽空格")
        self.rows = QCheckBox("删空行")
        self.columns = QCheckBox("删空列")
        card.body.addLayout(_line(self.invisible, None, self.rows, self.columns))
        self.numbers = QCheckBox("文本转数字")
        self.dates = QCheckBox("统一日期")
        self.num_fmt = _combo(NUMBERS)
        self.date_fmt = _combo({d: d for d in DATES})
        for check, combo in ((self.numbers, self.num_fmt), (self.dates, self.date_fmt)):
            card.body.addLayout(_line(check, None, combo))
            check.toggled.connect(combo.setEnabled)
        self.flags = {"invisible": self.invisible, "rows": self.rows, "columns": self.columns,
                      "numbers": self.numbers, "dates": self.dates}
        self.choices = {"space": self.space, "line": self.line, "number": self.num_fmt, "date": self.date_fmt}
        settings = user_settings()
        for key, box in self.flags.items():
            box.setChecked(settings.value(f"clean/{key}", key != "columns", type=bool))
        for key, combo in self.choices.items():
            index = combo.findData(settings.value(f"clean/{key}", combo.currentData()))
            combo.setCurrentIndex(max(0, index))
        self.num_fmt.setEnabled(self.numbers.isChecked())
        self.date_fmt.setEnabled(self.dates.isChecked())
        card.body.addStretch(1)
        self.summary = QLabel()
        self.summary.setObjectName("InfoBadge")
        self.summary.setWordWrap(True)
        self.details = QLabel()
        self.details.setObjectName("CardSubtitle")
        self.details.setWordWrap(True)
        self.details.setTextFormat(Qt.PlainText)
        self.stats = QLabel()
        self.stats.setObjectName("CardSubtitle")
        card.body.addLayout(_line(self.summary, None, _button("重新识别", self._schedule, "ChipButton")))
        card.body.addWidget(self.details)
        card.body.addWidget(self.stats)
        output = BentoCard("03  另存为新文件", "每个原文件单独输出为「原名_已整理.xlsx」，重名自动编号")
        self.open_button = _button("打开目录", self._open)
        self.open_button.setEnabled(False)
        self.run_button = _button("开始整理", self._run, "PrimaryButton")
        output.add_action(self.open_button)
        output.add_action(self.run_button)
        self.directory = QLineEdit()
        self.directory.setPlaceholderText("默认保存到各自原文件所在目录")
        output.body.addLayout(_line("输出目录", self.directory, _button("选择…", self._browse)))
        self.bento_grid.add_card(self.file_panel, 0, 0, 6)
        self.bento_grid.add_card(card, 0, 6, 6)
        self.bento_grid.add_card(output, 1, 0, 12)
        self._mount_grid()
        self.timer = QTimer(self)
        self.timer.setSingleShot(True)
        self.timer.timeout.connect(self._scan)
        self.file_panel.filesChanged.connect(self._files_changed)
        self.sheet.currentIndexChanged.connect(self._schedule)
        self.header.valueChanged.connect(self._schedule)
        for check in self.flags.values():
            check.toggled.connect(self._summary)
        self._schedule()

    def receive_paths(self, paths):
        self.file_panel.add_paths(paths)

    def save_settings(self):
        settings = user_settings()
        for key, box in self.flags.items():
            settings.setValue(f"clean/{key}", box.isChecked())
        for key, combo in self.choices.items():
            settings.setValue(f"clean/{key}", combo.currentData())

    def options(self):
        return Settings(Rule(self.space.currentData(), self.line.currentData(), self.invisible.isChecked()),
                        self.rows.isChecked(), self.columns.isChecked(), self.num_fmt.currentData(),
                        self.date_fmt.currentData(), self.numbers.isChecked(), self.dates.isChecked())

    def _files_changed(self):
        self.sheet.blockSignals(True)
        self.sheet.setCurrentIndex(0)
        while self.sheet.count() > 2:
            self.sheet.removeItem(2)
        self.sheet.blockSignals(False)
        self._schedule()

    def _schedule(self):
        self.generation += 1
        self.timer.stop()
        if self._scan_runner and self._scan_runner.busy:
            self._scan_runner.cancel()
        self.plans, self.rules = [], {}
        self.run_button.setEnabled(False)
        self.edit.setEnabled(False)
        files = self.file_panel.files()
        self.summary.setText("正在识别…" if files else "等待导入文件")
        self.stats.clear()
        self.details.setText("逐表识别数字和日期，编号默认保留文本。")
        if files:
            self.timer.start(200)

    def _scan(self):
        token = self.generation
        self.scan_runner.start(
            CleanScanWorker(self.file_panel.files(), self.sheet.currentData(), self.header.value()),
            chain=True, on_success=lambda plans: self._ready(plans) if token == self.generation else None,
            on_failed=lambda msg: self._failed(msg) if token == self.generation else None)

    def _failed(self, message):
        self.summary.setText("识别失败，请查看日志")
        self.details.setText(message[:70])
        if self.sheet.count() == 2:
            token = self.generation
            self.scan_runner.start(CommonSheetsWorker(self.file_panel.files()), chain=True,
                                   on_success=lambda names: self._names(names) if token == self.generation else None)

    def _names(self, names):
        for name in names:
            self.sheet.addItem(f"按名称 · {name}", name)

    def _ready(self, plans):
        self.plans = plans
        if self.sheet.count() == 2:
            self._names(name for name in plans[0].names if all(name in plan.names for plan in plans))
        self.edit.setEnabled(True)
        self.run_button.setEnabled(True)
        self._summary()

    def _summary(self):
        if not self.plans:
            return
        settings = self.options()
        counts = {"number": 0, "date": 0}
        names = []
        sheets = [sheet for file in self.plans for sheet in file.sheets]
        for sheet in sheets:
            for c, key in sheet.fields.items():
                rule = self.rules.get(key, settings.default)
                kind = effective_type(sheet.profiles[c], rule, settings)
                if kind != "keep":
                    counts[kind] += 1
                    names.append(key[0] or get_column_letter(c))
        self.summary.setText(f"{len(sheets)} 张表 · 数字 {counts['number']} 列 · 日期 {counts['date']} 列"
                             + (f" · 自定 {len(self.rules)} 列" if self.rules else ""))
        info = "、".join(dict.fromkeys(names)) or "保留原数据类型"
        if len(sheets) == 1:
            info = f"表头第 {sheets[0].header} 行 · {info}"
        if any(s.protected and ((settings.rows and s.rows) or (settings.columns and s.cols)) for s in sheets):
            info = "存在引用或布局保护，部分表不删行列。 " + info
        self.details.setToolTip(info)
        self.details.setText(info[:58] + ("…" if len(info) > 58 else ""))
        spaces = sum(p.whitespace for sheet in sheets for p in sheet.profiles.values())
        breaks = sum(p.breaks for sheet in sheets for p in sheet.profiles.values())
        rows = sum(len(sheet.rows) for sheet in sheets)
        cols = sum(len(sheet.cols) for sheet in sheets)
        self.stats.setText(f"检测到含空白字符 {spaces} 格 · 换行 {breaks} 格 · 空行 {rows} · 空列 {cols}")

    def _edit(self):
        dialog = ColumnDialog(self)
        if dialog.exec():
            self.rules = dialog.rules
            self._summary()
        dialog.deleteLater()

    def _browse(self):
        path = QFileDialog.getExistingDirectory(self, "选择整理结果目录", self.directory.text())
        if path:
            self.directory.setText(path)

    def _run(self):
        notice = self.file_panel.filter_notice()
        if notice and QMessageBox.question(self, "确认处理范围", notice + "继续处理全部文件？") != QMessageBox.Yes:
            return
        self.runner.start(CleanWorker(self.plans, self.options(), self.rules, self.directory.text().strip()),
                          on_success=self._success,
                          on_failed=lambda msg: QMessageBox.critical(self, "整理失败", msg))

    def _success(self, result):
        self.last_path = result.paths[-1]
        self.open_button.setEnabled(True)
        QMessageBox.information(self, "整理完成", result.describe() + "\n\n" + self.last_path)

    def _open(self):
        try:
            open_output_location(self.last_path)
        except OSError as exc:
            QMessageBox.warning(self, "无法打开目录", str(exc))

    def shutdown_scans(self, msecs=3000):
        self.timer.stop()
        self.generation += 1
        return super().shutdown_scans(msecs)
