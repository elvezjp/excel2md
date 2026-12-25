# -*- coding: utf-8 -*-
"""警告と経過の通知。

仕様書参照: §9 エラーハンドリング

ロガー ``excel2md`` へ出力する。CLI は標準エラー出力へ表示し、ライブラリとして使う場合の
表示先は呼び出し側の logging 設定に従う。
"""

import logging
from contextlib import contextmanager
from contextvars import ContextVar
from typing import Iterator, List, Optional

logger = logging.getLogger("excel2md")

_collected: ContextVar[Optional[List[str]]] = ContextVar("excel2md_warnings", default=None)


def warn(msg: str) -> None:
    messages = _collected.get()
    if messages is not None:
        messages.append(msg)
    logger.warning(msg)


def info(msg: str) -> None:
    logger.info(msg)


@contextmanager
def collect_warnings() -> Iterator[List[str]]:
    """この文脈の中で出た警告を集める。並行する変換の警告は混ざらない。"""
    messages: List[str] = []
    token = _collected.set(messages)
    try:
        yield messages
    finally:
        _collected.reset(token)
