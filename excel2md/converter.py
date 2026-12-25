# -*- coding: utf-8 -*-
"""ExcelConverter — xlsx を Markdown に変換する高水準 API。"""
from __future__ import annotations

from pathlib import Path
from typing import IO, Any, Dict, List, Optional, Union

from .config import ConversionConfig
from .output import collect_warnings
from .runner import convert_and_write, convert_workbook, summarize_paths

InputType = Union[bytes, bytearray, str, Path, IO[bytes]]
OutputPathType = Union[str, Path]


class ExcelConverter:
    """xlsx を Markdown に変換する高水準 API。

    Examples:
        >>> from excel2md import ConversionConfig, ExcelConverter
        >>> cfg = ConversionConfig(hyperlink_mode="inline")
        >>> result = ExcelConverter(cfg).convert("spec.xlsx")
        >>> result["markdown"]
        '# CSV出力: spec.xlsx\\n...'
    """

    def __init__(self, config: Optional[ConversionConfig] = None):
        self.config = config if config is not None else ConversionConfig()

    def convert(
        self,
        source: InputType,
        output_path: Optional[OutputPathType] = None,
        source_name: Optional[str] = None,
    ) -> Dict[str, Any]:
        """xlsx を Markdown に変換する。

        出力先を指定しなければ、ファイルを一切作らずに結果だけを返す。

        Args:
            source: ブックのパス、内容 (bytes)、またはバイナリーモードのファイルオブジェクト。
            output_path: Markdown の書き出し先。省略すると、config.csv_output_dir が
                あれば (CSV Markdown のみ) そこへ書き出し、なければ書き出さない。
            source_name: Markdown に元のファイル名として書く名前。省略時はパスの
                ファイル名で、パスがなければ ``input.xlsx``。

        Returns:
            次のキーを持つ辞書。

            - ``markdown`` (str): 生成された Markdown。シート分割時は最初のシートの分
            - ``documents`` (dict[str, str]): ファイル名 → Markdown。すべての Markdown
            - ``files`` (dict[str, bytes]): Markdown から見た相対パス → 抽出した画像
            - ``warnings`` (list[str]): 変換できなかった要素などの警告
            - ``output_path`` (str | None): 書き出した (最初の) Markdown のパス
            - ``result`` (str | None): ``run()`` と同じ形の、書き出し結果の文字列
        """
        if hasattr(source, "read"):
            source_name = source_name or Path(str(getattr(source, "name", None) or "input.xlsx")).name
            source = source.read()
        if isinstance(source, (bytes, bytearray)):
            source = bytes(source)
            source_name = source_name or "input.xlsx"
        else:
            source = Path(source)
            source_name = source_name or source.name

        config = self.config
        writes_csv_dir = config.csv_markdown_enabled and config.csv_output_dir
        paths: List[str] = []
        with collect_warnings() as warnings:
            if output_path is not None or writes_csv_dir:
                conversion, paths = convert_and_write(source, config, source_name, output_path, ".")
            else:
                conversion = convert_workbook(source, config, source_name)

        return {
            "markdown": next(iter(conversion.documents.values()), ""),
            "documents": conversion.documents,
            "files": conversion.files,
            "warnings": warnings,
            "output_path": paths[0] if paths else None,
            "result": summarize_paths(paths, config),
        }


def convert_to_markdown(
    source: InputType,
    output_path: Optional[OutputPathType] = None,
    source_name: Optional[str] = None,
    **config_kwargs: Any,
) -> Dict[str, Any]:
    """``ExcelConverter`` のワンショット版。

    ``config_kwargs`` から ``ConversionConfig`` を組み立てる:

        >>> from excel2md import convert_to_markdown
        >>> md = convert_to_markdown("spec.xlsx")["markdown"]
        >>> md_inline = convert_to_markdown("spec.xlsx", hyperlink_mode="inline")["markdown"]
        >>> with open("spec.xlsx", "rb") as f:
        ...     md_from_file = convert_to_markdown(f)["markdown"]
    """
    config = ConversionConfig(**config_kwargs)
    return ExcelConverter(config).convert(source, output_path=output_path, source_name=source_name)
