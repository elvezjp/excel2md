# -*- coding: utf-8 -*-
"""以前の名前で検証機能を使うための入口。実装は verify_markdown にある。"""

from .csv_metadata import metadata_from_data
from .verify_markdown import main, verify_markdown

verify_csv_markdown = verify_markdown

__all__ = ["main", "metadata_from_data", "verify_csv_markdown"]
