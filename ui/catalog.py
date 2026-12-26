"""工作区入口清单。显示顺序由元组决定，数字快捷键独立于位置。"""

from dataclasses import dataclass

from .compare_tab import CompareTab
from .clean_tab import CleanTab
from .merge_tab import MergeTab
from .page import WorkspacePage
from .rename_tab import RenameTab
from .split_tab import SplitTab


@dataclass(frozen=True)
class PageSpec:
    key: str
    title: str
    page_type: type[WorkspacePage]
    description: str
    shortcut: int | None = None


PAGES = (
    PageSpec("merge", "多表合并", MergeTab, "单 Sheet 纵向合并 / 多 Sheet 工作簿 / 合并全部工作表", 1),
    PageSpec("split", "表格拆分", SplitTab, "按列值分组 / 按工作表拆成独立文件", 2),
    PageSpec("rename", "批量重命名", RenameTab, "前缀/后缀/替换/大小写/序号/实时预览/安全撤销", 3),
    PageSpec("compare", "两表比对", CompareTab, "单列或组合键匹配 / 增删变更明细 / 重复键与空键排查", 4),
    PageSpec("clean", "数据整理", CleanTab, "按列清理空格与换行 / 删除空行列 / 文本转数字 / 统一日期", 5),
)


def validate_pages(pages: tuple[PageSpec, ...]) -> None:
    """在创建页面和绑定信号之前发现配置冲突。"""
    if not pages:
        raise ValueError("至少需要一个工作区页面")
    keys = set()
    shortcuts = set()
    for spec in pages:
        if not spec.key.strip() or spec.key in keys or not spec.title.strip():
            raise ValueError(f"页面标识重复或缺少标识、标题：{spec.key}")
        keys.add(spec.key)
        if not issubclass(spec.page_type, WorkspacePage):
            raise TypeError(f"页面必须继承 WorkspacePage：{spec.key}")
        if spec.shortcut is not None:
            if type(spec.shortcut) is not int or spec.shortcut not in range(1, 10) or spec.shortcut in shortcuts:
                raise ValueError(f"页面快捷键重复或超出范围：{spec.shortcut}")
            shortcuts.add(spec.shortcut)
