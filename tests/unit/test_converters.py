# ///////////////////////////////////////////////////////////////
# test_converters - EzXl I/O converter tests
# Project: EzXl
# ///////////////////////////////////////////////////////////////

"""
Unit tests for the format conversion utilities in ``ezxl.io._converters``.

All tests operate on closed files using the ``sample_xlsx`` and
``sample_csv`` fixtures defined in ``conftest.py``.  No running Excel
process or COM connection is required.
"""

from __future__ import annotations

# ///////////////////////////////////////////////////////////////
# IMPORTS
# ///////////////////////////////////////////////////////////////
# Standard library imports
from pathlib import Path

# Third-party imports
import openpyxl
import polars as pl
import pytest

# Local imports
from ezxl.io._converters import (
    csv_to_xlsx,
    read_csv,
    read_excel,
    read_sheet,
    xlsx_to_csv,
)

# ///////////////////////////////////////////////////////////////
# FIXTURES
# ///////////////////////////////////////////////////////////////


@pytest.fixture
def two_sheet_xlsx(temp_dir: Path) -> Path:
    """Create a workbook with two sheets, ``First`` and ``Second``.

    Args:
        temp_dir: Temporary directory fixture.

    Returns:
        Path: Absolute path to the created ``.xlsx`` file.
    """
    path = temp_dir / "two_sheets.xlsx"
    wb = openpyxl.Workbook()
    first = wb.active
    assert first is not None
    first.title = "First"
    first.append(["a"])
    first.append([1])
    second = wb.create_sheet("Second")
    second.append(["b"])
    second.append([2])
    wb.save(path)
    return path


# ///////////////////////////////////////////////////////////////
# TESTS — read_excel
# ///////////////////////////////////////////////////////////////


@pytest.mark.unit
def test_should_read_excel_returns_dataframe(sample_xlsx: Path) -> None:
    """Verify that read_excel returns a non-empty polars DataFrame.

    The sample workbook has 2 data rows and 3 columns.

    Args:
        sample_xlsx: Path to the sample ``.xlsx`` fixture.
    """
    df = read_excel(sample_xlsx)
    assert isinstance(df, pl.DataFrame)
    assert df.shape == (2, 3)


@pytest.mark.unit
def test_should_read_excel_raises_on_missing_file(temp_dir: Path) -> None:
    """Verify that read_excel raises FileNotFoundError for a non-existent path.

    Args:
        temp_dir: Temporary directory fixture (used to build a non-existent path).
    """
    missing = temp_dir / "does_not_exist.xlsx"
    with pytest.raises(FileNotFoundError):
        read_excel(missing)


@pytest.mark.unit
def test_should_read_excel_forward_polars_args_kwargs(
    sample_xlsx: Path, monkeypatch
) -> None:  # type: ignore[no-untyped-def]
    """Verify that read_excel forwards native polars args/kwargs."""
    captured: dict[str, object] = {}

    def fake_read_excel(path, *args, **kwargs):  # type: ignore[no-untyped-def]
        captured["path"] = path
        captured["args"] = args
        captured["kwargs"] = kwargs
        return pl.DataFrame({"col_a": [1]})

    monkeypatch.setattr("ezxl.io._converters.pl.read_excel", fake_read_excel)

    df = read_excel(sample_xlsx, "Sheet1", "engine_marker", infer_schema_length=123)

    assert isinstance(df, pl.DataFrame)
    assert captured["args"] == ("engine_marker",)
    assert captured["kwargs"] == {
        "infer_schema_length": 123,
        "sheet_name": "Sheet1",
    }


@pytest.mark.unit
def test_should_return_a_dict_of_dataframes_when_read_excel_selects_every_sheet(
    two_sheet_xlsx: Path,
) -> None:
    """``sheet_id=0`` reads every sheet into a dict keyed by sheet name."""
    sheets = read_excel(two_sheet_xlsx, sheet_id=0)

    assert isinstance(sheets, dict)
    assert list(sheets) == ["First", "Second"]
    assert sheets["Second"].to_dicts() == [{"b": 2}]


# ///////////////////////////////////////////////////////////////
# TESTS — read_sheet
# ///////////////////////////////////////////////////////////////


@pytest.mark.unit
def test_should_return_rows_with_headers_when_read_sheet_reads_one_sheet(
    two_sheet_xlsx: Path,
) -> None:
    """A single sheet comes back row-major, headers first."""
    assert read_sheet(two_sheet_xlsx, "Second") == [["b"], [2]]
    assert read_sheet(two_sheet_xlsx, sheet_id=2) == [["b"], [2]]


@pytest.mark.unit
@pytest.mark.parametrize(
    "options",
    [
        {"sheet_id": 0},
        {"sheet_id": [1, 2]},
        {"sheet_name": ["First", "Second"]},
        {"sheet_name": ("First",)},
    ],
)
def test_should_raise_value_error_when_read_sheet_options_select_several_sheets(
    two_sheet_xlsx: Path, options: dict[str, object]
) -> None:
    """Multi-sheet options are rejected with a pointer to read_excel."""
    with pytest.raises(ValueError, match="read_excel"):
        read_sheet(two_sheet_xlsx, **options)


@pytest.mark.unit
def test_should_raise_value_error_when_polars_returns_several_sheets(
    sample_xlsx: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """A dict result is rejected even if the options did not look multi-sheet."""
    monkeypatch.setattr(
        "ezxl.io._converters.pl.read_excel",
        lambda *_args, **_kwargs: {"A": pl.DataFrame(), "B": pl.DataFrame()},
    )

    with pytest.raises(ValueError, match="2 sheets"):
        read_sheet(sample_xlsx)


# ///////////////////////////////////////////////////////////////
# TESTS — read_csv
# ///////////////////////////////////////////////////////////////


@pytest.mark.unit
def test_should_read_csv_returns_dataframe(sample_csv: Path) -> None:
    """Verify that read_csv returns a non-empty polars DataFrame.

    The sample CSV has 2 data rows and 3 columns.

    Args:
        sample_csv: Path to the sample ``.csv`` fixture.
    """
    df = read_csv(sample_csv)
    assert isinstance(df, pl.DataFrame)
    assert df.shape == (2, 3)


@pytest.mark.unit
def test_should_read_csv_raises_on_missing_file(temp_dir: Path) -> None:
    """Verify that read_csv raises FileNotFoundError for a non-existent path.

    Args:
        temp_dir: Temporary directory fixture (used to build a non-existent path).
    """
    missing = temp_dir / "does_not_exist.csv"
    with pytest.raises(FileNotFoundError):
        read_csv(missing)


@pytest.mark.unit
def test_should_read_csv_forward_polars_args_kwargs(
    sample_csv: Path, monkeypatch
) -> None:  # type: ignore[no-untyped-def]
    """Verify that read_csv forwards native polars args/kwargs."""
    captured: dict[str, object] = {}

    def fake_read_csv(path, *args, **kwargs):  # type: ignore[no-untyped-def]
        captured["path"] = path
        captured["args"] = args
        captured["kwargs"] = kwargs
        return pl.DataFrame({"col_a": [1]})

    monkeypatch.setattr("ezxl.io._converters.pl.read_csv", fake_read_csv)

    df = read_csv(sample_csv, ";", "latin1", "engine_marker", infer_schema_length=10)

    assert isinstance(df, pl.DataFrame)
    assert captured["args"] == ("engine_marker",)
    assert captured["kwargs"] == {
        "infer_schema_length": 10,
        "separator": ";",
        "encoding": "latin1",
    }


# ///////////////////////////////////////////////////////////////
# TESTS — xlsx_to_csv
# ///////////////////////////////////////////////////////////////


@pytest.mark.unit
def test_should_xlsx_to_csv_creates_output_file(
    sample_xlsx: Path, temp_dir: Path
) -> None:
    """Verify that xlsx_to_csv writes a CSV file to the destination path.

    Checks that the output file exists and is non-empty after the call.

    Args:
        sample_xlsx: Path to the sample ``.xlsx`` fixture.
        temp_dir: Temporary directory fixture (used as the output location).
    """
    dest = temp_dir / "output.csv"
    xlsx_to_csv(sample_xlsx, dest)
    assert dest.exists()
    assert dest.stat().st_size > 0


@pytest.mark.unit
def test_should_xlsx_to_csv_forward_write_csv_args_kwargs(monkeypatch) -> None:  # type: ignore[no-untyped-def]
    """Verify that xlsx_to_csv forwards args/kwargs to DataFrame.write_csv."""
    captured: dict[str, object] = {}

    class DummyDataFrame:
        def write_csv(self, path, *args, **kwargs):  # type: ignore[no-untyped-def]
            captured["path"] = path
            captured["args"] = args
            captured["kwargs"] = kwargs

    monkeypatch.setattr(
        "ezxl.io._converters.read_excel",
        lambda *_args, **_kwargs: DummyDataFrame(),
    )

    xlsx_to_csv(
        "dummy.xlsx", "dummy.csv", None, ";", "engine_marker", quote_style="always"
    )

    assert captured["args"] == ("engine_marker",)
    assert captured["kwargs"] == {
        "quote_style": "always",
        "separator": ";",
    }


# ///////////////////////////////////////////////////////////////
# TESTS — csv_to_xlsx
# ///////////////////////////////////////////////////////////////


@pytest.mark.unit
def test_should_csv_to_xlsx_creates_output_file(
    sample_csv: Path, temp_dir: Path
) -> None:
    """Verify that csv_to_xlsx writes an Excel file to the destination path.

    Checks that the output file exists and is non-empty after the call.

    Args:
        sample_csv: Path to the sample ``.csv`` fixture.
        temp_dir: Temporary directory fixture (used as the output location).
    """
    dest = temp_dir / "output.xlsx"
    csv_to_xlsx(sample_csv, dest)
    assert dest.exists()
    assert dest.stat().st_size > 0


@pytest.mark.unit
def test_should_csv_to_xlsx_forward_write_excel_args_kwargs(monkeypatch) -> None:  # type: ignore[no-untyped-def]
    """Verify that csv_to_xlsx forwards args/kwargs to DataFrame.write_excel."""
    captured: dict[str, object] = {}

    class DummyDataFrame:
        def write_excel(self, path, *args, **kwargs):  # type: ignore[no-untyped-def]
            captured["path"] = path
            captured["args"] = args
            captured["kwargs"] = kwargs

    monkeypatch.setattr(
        "ezxl.io._converters.read_csv",
        lambda *_args, **_kwargs: DummyDataFrame(),
    )

    csv_to_xlsx("dummy.csv", "dummy.xlsx", "Data", "engine_marker", autofit=True)

    assert captured["args"] == ("engine_marker",)
    assert captured["kwargs"] == {
        "autofit": True,
        "worksheet": "Data",
    }
