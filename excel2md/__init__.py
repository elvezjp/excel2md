# -*- coding: utf-8 -*-
"""excel2md package."""

from importlib.metadata import PackageNotFoundError, version

try:
    __version__ = version("excel2md")
except PackageNotFoundError:  # pragma: no cover - source tree without installed metadata
    __version__ = "0+unknown"

# ライブラリとしての公開 API (issue #16)
from .config import ConversionConfig
from .converter import ExcelConverter, convert_to_markdown

# Library-level exception types (issue #36)
from .exceptions import ExcelConversionError, OutputError, WorkbookLimitError, WorkbookOpenError

# Backward-compatible re-exports for the v1.x public API surface
# (see issue #15 — these symbols moved into submodules in v2.x and stopped
# being importable from ``excel2md`` / ``excel_to_md``).
from .table_formatting import is_code_block, build_code_block_from_rows

__all__ = [
    "__version__",
    "ConversionConfig",
    "ExcelConverter",
    "convert_to_markdown",
    "ExcelConversionError",
    "OutputError",
    "WorkbookLimitError",
    "WorkbookOpenError",
    "is_code_block",
    "build_code_block_from_rows",
]
