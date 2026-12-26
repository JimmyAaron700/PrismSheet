"""整理页扫描与写出任务。"""
from core.cleaner import scan_files, clean_files
from core.common import read_sheet_names
from .base import BaseWorker


class CommonSheetsWorker(BaseWorker):
    """首表为空或表头不合适时，仍允许从下拉框改选其他表。"""

    def __init__(self, files):
        super().__init__()
        self.files = files

    def work(self, reporter):
        names = read_sheet_names(self.files[0])
        for path in self.files[1:]:
            reporter.check_cancel()
            available = set(read_sheet_names(path))
            names = [n for n in names if n in available]
        return names


class CleanScanWorker(BaseWorker):
    def __init__(self, files, sheet, header):
        super().__init__()
        self.args = files, sheet, header

    def work(self, reporter):
        return scan_files(*self.args, reporter=reporter)


class CleanWorker(BaseWorker):
    def __init__(self, plans, settings, overrides, directory):
        super().__init__()
        self.args = plans, settings, overrides, directory

    def work(self, reporter):
        return clean_files(*self.args, reporter=reporter)
