"""比对页的表头扫描与报告生成任务。"""
from core.comparer import CompareOptions, TableSource, compare_tables, headers
from .base import BaseWorker


class HeaderWorker(BaseWorker):
    def __init__(self, source: TableSource):
        super().__init__()
        self.source = source

    def work(self, reporter):
        return headers(self.source)


class CompareWorker(BaseWorker):
    def __init__(self, options: CompareOptions):
        super().__init__()
        self.options = options

    def work(self, reporter):
        return compare_tables(self.options, reporter)
