# ///////////////////////////////////////////////////////////////
# test_formatters - EzXl closed-file formatter tests
# Project: EzXl
# ///////////////////////////////////////////////////////////////

"""
Unit tests for ``ezxl.io._formatters``.

These tests exercise both the successful formatting flow and the main
error branches raised by ``ExcelFormatter.save()``. All scenarios work on
closed files only and do not require a running Excel process.
"""

from __future__ import annotations

# ///////////////////////////////////////////////////////////////
# IMPORTS
# ///////////////////////////////////////////////////////////////
# Standard library imports
from pathlib import Path
from typing import Any

# Third-party imports
import openpyxl
import pytest
from openpyxl.styles import Alignment

# Local imports
from ezxl.exceptions import FormatterError
from ezxl.io import _formatters
from ezxl.io._formatters import ExcelFormatter, _iter_cells

# ///////////////////////////////////////////////////////////////
# TESTS — construction
# ///////////////////////////////////////////////////////////////


@pytest.mark.unit
def test_should_raise_filenotfound_when_formatter_source_is_missing(
    temp_dir: Path,
) -> None:
    """Verify that ``ExcelFormatter`` rejects a missing workbook path."""
    missing = temp_dir / "missing.xlsx"

    with pytest.raises(FileNotFoundError):
        ExcelFormatter(missing)


# ///////////////////////////////////////////////////////////////
# TESTS — helper iteration
# ///////////////////////////////////////////////////////////////


@pytest.mark.unit
def test_should_iter_cells_support_single_cell_and_range(sample_xlsx: Path) -> None:
    """Verify that ``_iter_cells`` yields cells for single refs and ranges."""
    workbook = openpyxl.load_workbook(sample_xlsx)
    worksheet = workbook.active

    assert worksheet is not None

    single = list(_iter_cells(worksheet, "A1"))
    range_cells = list(_iter_cells(worksheet, "A1:B2"))

    assert len(single) == 1
    assert single[0].coordinate == "A1"
    assert [cell.coordinate for cell in range_cells] == ["A1", "B1", "A2", "B2"]


def _flatten_reference(worksheet: Any, ref: str) -> list[str]:
    """Return the coordinates ``worksheet[ref]`` covers, in its own order."""
    selection = worksheet[ref]
    if hasattr(selection, "coordinate"):
        return [selection.coordinate]
    return [
        cell.coordinate
        for group in selection
        for cell in (group if isinstance(group, tuple) else (group,))
    ]


@pytest.mark.unit
@pytest.mark.parametrize("ref", ["A1", "A1:A1", "B2:C3", "1:2", "2", "A:B", "C"])
def test_should_iter_cells_match_worksheet_indexing_when_given_any_reference(
    sample_xlsx: Path, ref: str
) -> None:
    """Row-wise iteration must cover the same cells, in the same order."""
    workbook = openpyxl.load_workbook(sample_xlsx)
    worksheet = workbook.active
    assert worksheet is not None

    expected = _flatten_reference(worksheet, ref)

    assert [cell.coordinate for cell in _iter_cells(worksheet, ref)] == expected


@pytest.mark.unit
def test_should_iter_cells_yield_first_cell_before_building_range_when_range_is_large(
    sample_xlsx: Path,
) -> None:
    """A large range must be read row by row, not built in full first.

    Regression guard: ``ws[ref]`` created every cell of the range before the
    first one was formatted.
    """
    workbook = openpyxl.load_workbook(sample_xlsx)
    worksheet = workbook.active
    assert worksheet is not None
    cells_before = len(worksheet._cells)

    first = next(_iter_cells(worksheet, "A1:C100000"))

    assert first.coordinate == "A1"
    assert len(worksheet._cells) - cells_before <= 3


# ///////////////////////////////////////////////////////////////
# TESTS — successful formatting
# ///////////////////////////////////////////////////////////////


@pytest.mark.unit
def test_should_apply_buffered_operations_when_saving_in_place(
    sample_xlsx: Path,
) -> None:
    """Verify that all buffered style and sizing operations are persisted."""
    (
        ExcelFormatter(sample_xlsx)
        .column_width("A", 22)
        .row_height(1, 30)
        .font("A1:C1", bold=True, italic=True, size=14, color="FF0000")
        .fill("A1:C1", "4F81BD")
        .border("A1:C1", style="thin")
        .align("A1:C1", horizontal="center", vertical="top", wrap=True)
        .save()
    )

    workbook = openpyxl.load_workbook(sample_xlsx)
    worksheet = workbook.active

    assert worksheet is not None
    assert worksheet.column_dimensions["A"].width == 22
    assert worksheet.row_dimensions[1].height == 30

    header_cell = worksheet["A1"]
    assert header_cell.font.bold is True
    assert header_cell.font.italic is True
    assert header_cell.font.size == 14
    assert str(header_cell.font.color.rgb).endswith("FF0000")
    assert header_cell.fill.fill_type == "solid"
    assert str(header_cell.fill.fgColor.rgb).endswith("4F81BD")
    assert header_cell.border.left.style == "thin"
    assert header_cell.border.right.style == "thin"
    assert header_cell.border.top.style == "thin"
    assert header_cell.border.bottom.style == "thin"
    assert header_cell.alignment.horizontal == "center"
    assert header_cell.alignment.vertical == "top"
    assert header_cell.alignment.wrap_text is True


@pytest.mark.unit
def test_should_preserve_each_cell_alignment_when_only_horizontal_is_set(
    sample_xlsx: Path,
) -> None:
    """A range update must not replace the distinct styles already on its cells."""
    with sample_xlsx.open("rb") as source:
        workbook = openpyxl.load_workbook(source)
    worksheet = workbook.active
    assert worksheet is not None
    worksheet["A1"].alignment = Alignment(
        horizontal="left", vertical="top", textRotation=30, wrapText=True, indent=2
    )
    worksheet["B1"].alignment = Alignment(
        horizontal="right", vertical="bottom", textRotation=15, shrinkToFit=True
    )
    workbook.save(sample_xlsx)
    workbook.close()

    ExcelFormatter(sample_xlsx).align("A1:B1", horizontal="center").save()

    with sample_xlsx.open("rb") as source:
        workbook = openpyxl.load_workbook(source)
    worksheet = workbook.active
    assert worksheet is not None
    assert worksheet["A1"].alignment == Alignment(
        horizontal="center", vertical="top", textRotation=30, wrapText=True, indent=2
    )
    assert worksheet["B1"].alignment == Alignment(
        horizontal="center", vertical="bottom", textRotation=15, shrinkToFit=True
    )
    workbook.close()


@pytest.mark.unit
def test_should_disable_wrap_without_resetting_alignment_when_false_is_explicit(
    sample_xlsx: Path,
) -> None:
    """False overrides wrapping while supplied and omitted directions compose."""
    (
        ExcelFormatter(sample_xlsx)
        .align("A1", horizontal="right", wrap=True)
        .align("A1", vertical="top", wrap=False)
        .save()
    )

    with sample_xlsx.open("rb") as source:
        workbook = openpyxl.load_workbook(source)
    worksheet = workbook.active
    assert worksheet is not None
    assert worksheet["A1"].alignment.horizontal == "right"
    assert worksheet["A1"].alignment.vertical == "top"
    # A false wrap can be omitted in the serialized Excel style.
    assert not worksheet["A1"].alignment.wrap_text
    workbook.close()


@pytest.mark.unit
def test_should_save_formatted_workbook_to_new_destination(
    sample_xlsx: Path, temp_dir: Path
) -> None:
    """Verify that ``save(dest=...)`` writes to a new workbook path."""
    dest = temp_dir / "formatted.xlsx"

    ExcelFormatter(sample_xlsx).column_width("B", 18).save(dest)

    assert dest.exists()

    source_workbook = openpyxl.load_workbook(sample_xlsx)
    source_sheet = source_workbook.active
    assert source_sheet is not None

    dest_workbook = openpyxl.load_workbook(dest)
    dest_sheet = dest_workbook.active
    assert dest_sheet is not None

    assert source_sheet.column_dimensions["B"].width != 18
    assert dest_sheet.column_dimensions["B"].width == 18


# ///////////////////////////////////////////////////////////////
# TESTS — error handling
# ///////////////////////////////////////////////////////////////


@pytest.mark.unit
def test_should_raise_formatter_error_when_workbook_open_fails(
    sample_xlsx: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """Verify that workbook-open failures are wrapped in ``FormatterError``."""

    def _raise_open_error(_path: Path, **_kwargs: object) -> None:
        raise OSError("boom")

    monkeypatch.setattr(_formatters.openpyxl, "load_workbook", _raise_open_error)

    with pytest.raises(FormatterError, match="Failed to open workbook") as exc_info:
        ExcelFormatter(sample_xlsx).save()

    assert isinstance(exc_info.value.cause, OSError)


@pytest.mark.unit
def test_should_raise_formatter_error_when_workbook_has_no_active_sheet(
    sample_xlsx: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """Verify that a workbook without an active sheet is rejected."""

    class _WorkbookWithoutActiveSheet:
        active = None

        def save(self, _dest: str) -> None:
            raise AssertionError("save() should not be called when active is None")

    monkeypatch.setattr(
        _formatters.openpyxl,
        "load_workbook",
        lambda _path, **_kwargs: _WorkbookWithoutActiveSheet(),
    )

    with pytest.raises(FormatterError, match="has no active sheet"):
        ExcelFormatter(sample_xlsx).save()


@pytest.mark.unit
def test_should_raise_formatter_error_when_format_application_fails(
    sample_xlsx: Path,
) -> None:
    """Verify that invalid worksheet references are wrapped during formatting."""
    formatter = ExcelFormatter(sample_xlsx).font("not-a-ref", bold=True)

    with pytest.raises(FormatterError, match="Error applying formatting operation"):
        formatter.save()


@pytest.mark.unit
def test_should_raise_formatter_error_when_save_fails(
    sample_xlsx: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """Verify that write failures are wrapped in ``FormatterError``."""
    workbook = openpyxl.load_workbook(sample_xlsx)

    def _raise_save_error(_dest: str) -> None:
        raise PermissionError("locked")

    monkeypatch.setattr(
        _formatters.openpyxl, "load_workbook", lambda _path, **_kwargs: workbook
    )
    monkeypatch.setattr(workbook, "save", _raise_save_error)

    with pytest.raises(
        FormatterError, match="Failed to save formatted workbook"
    ) as exc_info:
        ExcelFormatter(sample_xlsx).column_width("A", 15).save()

    assert isinstance(exc_info.value.cause, PermissionError)


# ///////////////////////////////////////////////////////////////
# TESTS — style preservation & write safety
# ///////////////////////////////////////////////////////////////


@pytest.mark.unit
def test_should_preserve_unspecified_font_properties_when_setting_size(
    sample_xlsx: Path,
) -> None:
    """Verify that ``font()`` merges into the cell's font instead of replacing it.

    Regression guard: building a fresh ``Font()`` reset every property the
    caller did not pass — bold, name and underline were silently dropped when
    only the size was changed.
    """
    workbook = openpyxl.load_workbook(sample_xlsx)
    sheet = workbook.active
    assert sheet is not None
    sheet["A1"].font = openpyxl.styles.Font(
        bold=True, name="Arial", size=16, underline="single"
    )
    workbook.save(sample_xlsx)

    ExcelFormatter(sample_xlsx).font("A1", size=20).save()

    font = openpyxl.load_workbook(sample_xlsx)["Sheet1"]["A1"].font
    assert font.size == 20
    assert font.bold is True
    assert font.name == "Arial"
    assert font.underline == "single"


@pytest.mark.unit
def test_should_apply_requested_font_properties_when_setting_them(
    sample_xlsx: Path,
) -> None:
    """Merging must not stop an explicit value from being written."""
    ExcelFormatter(sample_xlsx).font(
        "A1", bold=True, italic=True, size=11, color="FF0000"
    ).save()

    font = openpyxl.load_workbook(sample_xlsx)["Sheet1"]["A1"].font
    assert (font.bold, font.italic, font.size) == (True, True, 11)
    assert font.color is not None
    # openpyxl normalises a 6-digit hex to ARGB; Excel ignores the alpha byte.
    assert str(font.color.rgb).endswith("FF0000")


@pytest.mark.unit
def test_should_leave_source_intact_when_save_fails_midwrite(
    sample_xlsx: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """Verify the in-place save is atomic.

    Regression guard: openpyxl opens the destination with ``ZipFile(path, "w")``,
    which truncates it before writing. A failure mid-write used to leave no
    original and no usable copy.
    """
    original = sample_xlsx.read_bytes()

    def _raise_save_error(dest: str) -> None:
        # Mimic openpyxl: truncate the target it was handed, then fail.
        Path(dest).write_bytes(b"")
        raise OSError("disk full")

    workbook = openpyxl.load_workbook(sample_xlsx)
    monkeypatch.setattr(
        _formatters.openpyxl, "load_workbook", lambda _path, **_kwargs: workbook
    )
    monkeypatch.setattr(workbook, "save", _raise_save_error)

    with pytest.raises(FormatterError):
        ExcelFormatter(sample_xlsx).fill("A1", "FFFF00").save()

    assert sample_xlsx.read_bytes() == original
    assert not list(sample_xlsx.parent.glob("*.ezxl-tmp"))


@pytest.mark.unit
def test_should_leave_unrelated_file_untouched_when_it_has_legacy_temp_name(
    sample_xlsx: Path,
) -> None:
    """A save must not overwrite or delete a file it did not create.

    Regression guard: saves used the fixed path ``<name>.ezxl-tmp`` and
    clobbered any file already there.
    """
    bystander = sample_xlsx.with_name(f"{sample_xlsx.name}.ezxl-tmp")
    bystander.write_bytes(b"not ours")

    ExcelFormatter(sample_xlsx).fill("A1", "FFFF00").save()

    assert bystander.read_bytes() == b"not ours"
    fill = openpyxl.load_workbook(sample_xlsx)["Sheet1"]["A1"].fill
    assert str(fill.fgColor.rgb).endswith("FFFF00")


@pytest.mark.unit
def test_should_use_distinct_temp_paths_when_saving_same_destination_twice(
    sample_xlsx: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """Two saves to one destination must never share a temporary path."""
    real_save = openpyxl.Workbook.save
    temp_paths: list[Path] = []

    def _record_save(workbook: openpyxl.Workbook, filename: str) -> None:
        temp_paths.append(Path(filename))
        real_save(workbook, filename)

    monkeypatch.setattr(openpyxl.Workbook, "save", _record_save)

    ExcelFormatter(sample_xlsx).column_width("A", 15).save()
    ExcelFormatter(sample_xlsx).column_width("B", 20).save()

    first, second = temp_paths
    assert first != second
    # resolve(): on Windows the fixture may hand out an 8.3 short path.
    destination_dir = sample_xlsx.parent.resolve()
    assert first.parent.parent.resolve() == destination_dir
    assert second.parent.parent.resolve() == destination_dir
    assert not first.parent.exists()
    assert not second.parent.exists()
    assert sorted(path.name for path in sample_xlsx.parent.iterdir()) == [
        sample_xlsx.name
    ]
