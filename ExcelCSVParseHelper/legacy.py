"""Explicit first-row compatibility for callers migrating from 1.2.4."""

from . import core as _core

__all__ = ["parse_range", "parse_from_excel"]


def parse_range(
    source_path=None, sheet=None, start_row=None, end_row=None,
    start_column=None, end_column=None, *, zero_nonfinite=False,
):
    """Use only the first requested row, even when end_row spans several rows."""
    return _core.parse_range(
        source_path, sheet, start_row, start_row or 1, start_column, end_column,
        zero_nonfinite=zero_nonfinite,
    )


def parse_from_excel(
    base_path, source_sheet, start_row, end_row, start_column, end_column,
    file_path, header, include_header, prefix_letter, start_int, *, zero_nonfinite=False,
):
    """Build the destination column using only the first requested row."""
    return _core.parse_from_excel(
        base_path, source_sheet, start_row, start_row or 1, start_column, end_column,
        file_path, header, include_header, prefix_letter, start_int, zero_nonfinite=zero_nonfinite,
    )
