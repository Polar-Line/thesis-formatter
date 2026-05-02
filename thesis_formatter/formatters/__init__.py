# thesis_formatter/formatters/__init__.py
"""Formatter 模块 — 导入即自动注册到全局注册表"""

from thesis_formatter.formatters.base import Formatter, register, get_formatter, all_formatters

# 按执行优先级导入（Page 最先）
from thesis_formatter.formatters import page       # noqa: F401 — 导入即注册
from thesis_formatter.formatters import defaults   # noqa: F401
from thesis_formatter.formatters import sections   # noqa: F401
from thesis_formatter.formatters import headings   # noqa: F401
from thesis_formatter.formatters import body       # noqa: F401
from thesis_formatter.formatters import abstract   # noqa: F401
from thesis_formatter.formatters import cover      # noqa: F401
from thesis_formatter.formatters import toc        # noqa: F401
from thesis_formatter.formatters import figures    # noqa: F401
from thesis_formatter.formatters import tables     # noqa: F401
from thesis_formatter.formatters import equations  # noqa: F401
from thesis_formatter.formatters import references # noqa: F401
from thesis_formatter.formatters import footnotes  # noqa: F401
from thesis_formatter.formatters import misc       # noqa: F401
