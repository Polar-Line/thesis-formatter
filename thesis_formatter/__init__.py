# thesis_formatter/__init__.py
"""毕业论文格式自动调整工具 — Thesis Formatter"""

from importlib.metadata import PackageNotFoundError, version

try:
    __version__ = version("thesis-formatter")
except PackageNotFoundError:
    __version__ = "0.3.0"
