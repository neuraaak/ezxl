# ///////////////////////////////////////////////////////////////
# _converters - Format conversion utilities
# Project: EzXl
# ///////////////////////////////////////////////////////////////

"""Format conversion utilities for Excel and CSV files.

Provides read and export paths backed by polars for high-throughput
data processing on closed files (no running Excel process required):

- ``read_excel``: read an ``.xlsx`` file into a polars DataFrame.
- ``read_csv``: read a ``.csv`` file into a polars DataFrame.
- ``xlsx_to_csv``: convert an Excel sheet to CSV via polars.
- ``csv_to_xlsx``: convert a CSV file to an ``.xlsx`` file via polars.
- ``read_sheet``: compatibility shim — returns ``list[list[Any]]`` for
  callers that expect the legacy row-major format.

All functions operate on **closed** files and require no running Excel
process.  polars delegates Excel I/O to ``fastexcel`` (a Rust-based
engine bundled with polars extras) which provides performance comparable
to the former ``python-calamine`` path.
"""

from __future__ import annotations

# ///////////////////////////////////////////////////////////////
# IMPORTS
# ///////////////////////////////////////////////////////////////
# Standard library imports
from collections.abc import Sequence
from pathlib import Path
from typing import Any, Literal, overload

# Third-party imports
import polars as pl
from ezplog.lib_mode import get_logger, get_printer

# ///////////////////////////////////////////////////////////////
# CONSTANTS
# ///////////////////////////////////////////////////////////////

logger = get_logger(__name__)
printer = get_printer()

# ///////////////////////////////////////////////////////////////
# FUNCTIONS
# ///////////////////////////////////////////////////////////////


def _requests_multiple_sheets(pl_kwargs: dict[str, Any]) -> bool:
    """Tell whether polars options ask for several worksheets at once.

    ``polars.read_excel`` returns a ``dict`` of DataFrames, not a single
    DataFrame, for ``sheet_id=0`` (every sheet), a sequence of
    ``sheet_id`` values, or a list or tuple of ``sheet_name`` values.

    Args:
        pl_kwargs: Keyword arguments meant for ``polars.read_excel``.

    Returns:
        bool: ``True`` if the options select more than one worksheet.
    """
    sheet_id = pl_kwargs.get("sheet_id")
    sheet_name = pl_kwargs.get("sheet_name")
    return (
        (isinstance(sheet_id, int) and not isinstance(sheet_id, bool) and sheet_id == 0)
        or (isinstance(sheet_id, Sequence) and not isinstance(sheet_id, str))
        or isinstance(sheet_name, list | tuple)
    )


@overload
def read_excel(
    source: str | Path,
    sheet: str | None = None,
    *pl_args: Any,
    sheet_id: Literal[0] | Sequence[int],
    **pl_kwargs: Any,
) -> dict[str, pl.DataFrame]: ...


@overload
def read_excel(
    source: str | Path,
    sheet: str | None = None,
    *pl_args: Any,
    sheet_name: list[str] | tuple[str, ...],
    **pl_kwargs: Any,
) -> dict[str, pl.DataFrame]: ...


@overload
def read_excel(
    source: str | Path,
    sheet: str | None = None,
    *pl_args: Any,
    **pl_kwargs: Any,
) -> pl.DataFrame: ...


def read_excel(
    source: str | Path,
    sheet: str | None = None,
    *pl_args: Any,
    **pl_kwargs: Any,
) -> pl.DataFrame | dict[str, pl.DataFrame]:
    """Read one or several Excel worksheets into polars DataFrames.

    Delegates to ``polars.read_excel`` which uses ``fastexcel`` (Rust)
    under the hood.  No running Excel process is required.

    A single worksheet — the default, ``sheet``, a ``sheet_name`` string
    or a non-zero ``sheet_id`` — comes back as one ``pl.DataFrame``.
    Options that select several worksheets — ``sheet_id=0`` (every
    sheet), a sequence of ``sheet_id`` values, or a list or tuple of
    ``sheet_name`` values — come back as a ``dict`` mapping each sheet
    name to its DataFrame, as ``polars.read_excel`` returns them.

    Args:
        source: Path to the source ``.xlsx`` / ``.xlsm`` file.
        sheet: Worksheet name to read.  Pass ``None`` to read the first
            sheet (polars default when ``sheet_name`` is omitted).
        *pl_args: Positional arguments forwarded to ``polars.read_excel``.
        **pl_kwargs: Keyword arguments forwarded to ``polars.read_excel``.
            If ``sheet`` is provided and ``sheet_name`` is not set, this
            function injects ``sheet_name=sheet`` for compatibility.

    Returns:
        pl.DataFrame | dict[str, pl.DataFrame]: The requested sheet as a
        polars DataFrame, with the first row used as column headers, or
        a ``dict`` of DataFrames keyed by sheet name when the options
        select several sheets.

    Raises:
        FileNotFoundError: If ``source`` does not exist.
        ImportError: If polars (or its ``fastexcel`` extra) is not
            installed.

    Example:
        >>> df = read_excel("report.xlsx", sheet="Data")
        >>> print(df.head())
        >>> sheets = read_excel("report.xlsx", sheet_id=0)
        >>> print(list(sheets))
    """
    source_path = Path(source).resolve()

    if not source_path.exists():
        raise FileNotFoundError(f"Source file not found: {source_path}")

    logger.debug("read_excel: %s (sheet=%r)", source_path, sheet)

    if sheet is not None and "sheet_name" not in pl_kwargs:
        pl_kwargs["sheet_name"] = sheet

    result: pl.DataFrame | dict[str, pl.DataFrame] = pl.read_excel(
        source_path, *pl_args, **pl_kwargs
    )

    if isinstance(result, dict):
        logger.debug("read_excel: read %d sheets from '%s'.", len(result), source_path)
    else:
        logger.debug("read_excel: read %d rows from '%s'.", len(result), source_path)
    return result


def read_csv(
    source: str | Path,
    separator: str = ",",
    encoding: str = "utf-8",
    *pl_args: Any,
    **pl_kwargs: Any,
) -> pl.DataFrame:
    """Read a CSV file into a polars DataFrame.

    Args:
        source: Path to the source ``.csv`` file.
        separator: Column delimiter character.  Defaults to ``","``
            (standard CSV).  Use ``"\\t"`` for TSV files.
        encoding: File encoding passed through to polars.  Defaults to
            ``"utf-8"``.
        *pl_args: Positional arguments forwarded to ``polars.read_csv``.
        **pl_kwargs: Keyword arguments forwarded to ``polars.read_csv``.
            ``separator`` and ``encoding`` are applied only when these
            keys are not already present in ``pl_kwargs``.

    Returns:
        pl.DataFrame: Parsed contents of the CSV file.

    Raises:
        FileNotFoundError: If ``source`` does not exist.

    Example:
        >>> df = read_csv("transactions.csv", separator=";")
        >>> print(df.schema)
    """
    source_path = Path(source).resolve()

    if not source_path.exists():
        raise FileNotFoundError(f"Source file not found: {source_path}")

    logger.debug("read_csv: %s (sep=%r, enc=%r)", source_path, separator, encoding)

    pl_kwargs.setdefault("separator", separator)
    pl_kwargs.setdefault("encoding", encoding)

    df: pl.DataFrame = pl.read_csv(source_path, *pl_args, **pl_kwargs)

    logger.debug("read_csv: read %d rows from '%s'.", len(df), source_path)
    return df


def xlsx_to_csv(
    source: str | Path,
    dest: str | Path,
    sheet: str | None = None,
    separator: str = ",",
    *pl_write_args: Any,
    **pl_write_kwargs: Any,
) -> None:
    """Convert an Excel workbook sheet to a CSV file using polars.

    Supersedes both the former ``xlsx_to_csv`` (openpyxl) and
    ``xlsx_to_csv_fast`` (python-calamine) functions.  polars uses
    ``fastexcel`` (Rust) for the read step, providing the same
    high-throughput characteristics as the former fast path.

    Args:
        source: Path to the source ``.xlsx`` / ``.xlsm`` file.
        dest: Destination ``.csv`` file path.  Parent directories must
            exist.
        sheet: Worksheet name to export.  Pass ``None`` to use the
            first sheet.
        separator: Column delimiter for the CSV output.  Defaults to
            ``","`` (standard CSV).
        *pl_write_args: Positional arguments forwarded to
            ``DataFrame.write_csv``.
        **pl_write_kwargs: Keyword arguments forwarded to
            ``DataFrame.write_csv``. ``separator`` is only applied when
            it is not already present.

    Raises:
        FileNotFoundError: If ``source`` does not exist.

    Example:
        >>> xlsx_to_csv("data.xlsx", "data.csv", sheet="Transactions")
        >>> xlsx_to_csv("data.xlsx", "data.tsv", separator="\\t")
    """
    dest_path = Path(dest).resolve()

    logger.debug(
        "xlsx_to_csv: %s → %s (sheet=%r, sep=%r)",
        Path(source).resolve(),
        dest_path,
        sheet,
        separator,
    )

    df = read_excel(source, sheet=sheet)

    pl_write_kwargs.setdefault("separator", separator)
    df.write_csv(dest_path, *pl_write_args, **pl_write_kwargs)

    logger.debug("xlsx_to_csv: completed — wrote %s", dest_path)
    printer.success(f"xlsx_to_csv: conversion complete — {dest_path}")


def csv_to_xlsx(
    source: str | Path,
    dest: str | Path,
    sheet_name: str = "Sheet1",
    *pl_write_args: Any,
    **pl_write_kwargs: Any,
) -> None:
    """Convert a CSV file to an Excel workbook using polars.

    Reads the CSV with polars and writes it as an ``.xlsx`` file.
    polars delegates the Excel write step to ``xlsxwriter`` or
    ``openpyxl`` depending on which is installed; no additional
    configuration is required.

    Args:
        source: Path to the source ``.csv`` file.
        dest: Destination ``.xlsx`` file path.  Parent directories must
            exist.
        sheet_name: Name of the worksheet to create in the output
            workbook.  Defaults to ``"Sheet1"``.
        *pl_write_args: Positional arguments forwarded to
            ``DataFrame.write_excel``.
        **pl_write_kwargs: Keyword arguments forwarded to
            ``DataFrame.write_excel``. ``worksheet`` is only applied when
            it is not already present.

    Raises:
        FileNotFoundError: If ``source`` does not exist.

    Example:
        >>> csv_to_xlsx("transactions.csv", "transactions.xlsx", sheet_name="Data")
    """
    dest_path = Path(dest).resolve()

    logger.debug(
        "csv_to_xlsx: %s → %s (sheet=%r)",
        Path(source).resolve(),
        dest_path,
        sheet_name,
    )

    df = read_csv(source)

    pl_write_kwargs.setdefault("worksheet", sheet_name)
    df.write_excel(dest_path, *pl_write_args, **pl_write_kwargs)

    logger.debug("csv_to_xlsx: completed — wrote %s", dest_path)
    printer.success(f"csv_to_xlsx: conversion complete — {dest_path}")


def read_sheet(
    source: str | Path,
    sheet: str | None = None,
    *pl_args: Any,
    **pl_kwargs: Any,
) -> list[list[Any]]:
    """Read a worksheet into a row-major list of lists (compatibility shim).

    Wraps ``read_excel`` and converts the resulting polars DataFrame to
    a ``list[list[Any]]`` via ``DataFrame.rows()``.  The first row
    contains the column headers as extracted by polars.

    This function exists for backwards compatibility with callers that
    pre-date the polars migration.  New code should use ``read_excel``
    directly to benefit from the full polars API.

    Args:
        source: Path to the source ``.xlsx`` / ``.xlsm`` file.
        sheet: Worksheet name to read.  Pass ``None`` to use the first
            sheet.
        *pl_args: Positional arguments forwarded to ``read_excel``.
        **pl_kwargs: Keyword arguments forwarded to ``read_excel``. They
            must select a single worksheet: ``sheet_id=0``, a sequence
            of ``sheet_id`` values and a list or tuple of ``sheet_name``
            values are rejected. Use ``read_excel`` to read several
            sheets at once.

    Returns:
        list[list[Any]]: Row-major 2D list of cell values.  The first
        row contains column headers; subsequent rows contain data
        values.  Empty cells are represented as ``None``.

    Raises:
        FileNotFoundError: If ``source`` does not exist.
        ValueError: If the options select more than one worksheet.

    Example:
        >>> data = read_sheet("report.xlsx", sheet="Data")
        >>> headers = data[0]
        >>> rows = data[1:]
    """
    logger.debug("read_sheet: %s (sheet=%r) — delegating to read_excel", source, sheet)

    if _requests_multiple_sheets(pl_kwargs):
        raise ValueError(
            "read_sheet reads a single worksheet, but the options select "
            f"several (sheet_id={pl_kwargs.get('sheet_id')!r}, "
            f"sheet_name={pl_kwargs.get('sheet_name')!r}). "
            "Use read_excel to read several sheets at once."
        )

    df = read_excel(source, sheet, *pl_args, **pl_kwargs)
    if not isinstance(df, pl.DataFrame):
        # Guards against a multi-sheet selection the check above missed.
        raise ValueError(
            "read_sheet reads a single worksheet, but polars returned "
            f"{len(df)} sheets. Use read_excel to read several sheets at once."
        )

    # Prepend column names as the first row to preserve the legacy contract
    # where callers expected headers in row 0. iter_rows streams instead of
    # materialising the whole table a second time next to the DataFrame.
    result: list[list[Any]] = [list(df.columns)]
    result.extend(list(row) for row in df.iter_rows())

    logger.debug("read_sheet: returning %d rows (incl. header).", len(result))
    return result
