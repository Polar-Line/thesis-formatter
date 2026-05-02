# thesis_formatter/formatters/__init__.py
"""Formatter 模块 — 导入即自动注册到全局注册表"""

from thesis_formatter.formatters.base import Formatter, register, get_formatter, all_formatters
