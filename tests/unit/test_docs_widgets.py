# ///////////////////////////////////////////////////////////////
# test_docs_widgets - Interactive documentation example tests
# Project: EzXl
# ///////////////////////////////////////////////////////////////

"""Unit tests for the examples shown by the interactive docs widgets.

They run every example the documentation can produce, check that the
committed fragments match the current ezxl API, and compare the JavaScript
renderer used in the browser with the Python one.
"""

from __future__ import annotations

# ///////////////////////////////////////////////////////////////
# IMPORTS
# ///////////////////////////////////////////////////////////////
# Standard library imports
import ast
import json
import runpy
import shutil
import subprocess
import sys
from pathlib import Path
from typing import Any
from unittest.mock import MagicMock

# Third-party imports
import openpyxl
import pytest

# ///////////////////////////////////////////////////////////////
# CONSTANTS
# ///////////////////////////////////////////////////////////////

ROOT = Path(__file__).resolve().parents[2]
WIDGETS = runpy.run_path(str(ROOT / ".scripts/dev/generate_docs_widgets.py"))
TASKS: dict[str, dict[str, Any]] = {t["id"]: t for t in WIDGETS["build_tasks"]()}
HOSTILE = "C:\\new\\\"</script><img src=x>{dest}\n\u2028'é😀.xlsx"

# ///////////////////////////////////////////////////////////////
# HELPERS
# ///////////////////////////////////////////////////////////////


def render(task_id: str, **answers: Any) -> str:
    """Render the example of a task."""
    return WIDGETS["render_example"](TASKS[task_id], answers)


def run(source: str) -> dict[str, Any]:
    """Execute an example and return its globals."""
    scope: dict[str, Any] = {}
    exec(compile(source, "<example>", "exec"), scope)  # noqa: S102
    return scope


@pytest.fixture
def samples(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> Path:
    """Work in a folder holding ``in.xlsx`` (two sheets) and ``in.csv``."""
    workbook = openpyxl.Workbook()
    first = workbook.active
    assert first is not None
    first.append(["a", "b"])
    first.append([1, 2])
    second = workbook.create_sheet("Second")
    second.append(["c", "d"])
    second.append([3, 4])
    workbook.save(tmp_path / "in.xlsx")
    (tmp_path / "in.csv").write_text("a,b\n1,2\n", encoding="utf-8")
    monkeypatch.chdir(tmp_path)
    return tmp_path


# ///////////////////////////////////////////////////////////////
# TESTS — generated fragments
# ///////////////////////////////////////////////////////////////


def test_should_match_the_committed_fragments_when_regenerated() -> None:
    """A changed signature or demo must come with regenerated fragments."""
    for path, expected in WIDGETS["render_all"]().items():
        assert path.read_text(encoding="utf-8") == expected, (
            f"{path.name} is out of date: run `uv run poe docs-widgets`"
        )


# ///////////////////////////////////////////////////////////////
# TESTS — cross-platform examples
# ///////////////////////////////////////////////////////////////


@pytest.mark.parametrize(
    ("answers", "expected"),
    [
        ({}, "a,b\n1,2\n"),
        ({"sheet": "Second"}, "c,d\n3,4\n"),
        ({"separator": "\t"}, "a\tb\n1\t2\n"),
        ({"sheet": "Second", "separator": ";"}, "c;d\n3;4\n"),
    ],
)
def test_should_write_the_csv_when_running_the_xlsx_to_csv_example(
    samples: Path, answers: dict[str, str], expected: str
) -> None:
    """Every option of the form reaches xlsx_to_csv."""
    run(render("xlsx-to-csv", source="in.xlsx", dest="out.csv", **answers))

    assert (samples / "out.csv").read_text(encoding="utf-8") == expected


@pytest.mark.parametrize(
    ("answers", "sheet"), [({}, "Sheet1"), ({"sheet_name": "Data"}, "Data")]
)
def test_should_write_the_workbook_when_running_the_csv_to_xlsx_example(
    samples: Path, answers: dict[str, str], sheet: str
) -> None:
    """The workbook holds the CSV rows under the requested sheet name."""
    run(render("csv-to-xlsx", source="in.csv", dest="out.xlsx", **answers))

    workbook = openpyxl.load_workbook(samples / "out.xlsx")
    assert workbook.sheetnames == [sheet]
    assert list(workbook[sheet].values) == [("a", "b"), (1, 2)]
    workbook.close()


@pytest.mark.parametrize(
    ("task_id", "source", "dest"),
    [("xlsx-to-csv", "in.xlsx", "in.csv"), ("csv-to-xlsx", "in.csv", "in.xlsx")],
)
def test_should_keep_the_file_when_the_destination_exists(
    samples: Path, task_id: str, source: str, dest: str
) -> None:
    """A copied example must not replace a file the reader already has."""
    before = (samples / dest).read_bytes()
    example = render(task_id, source=source, dest=dest)

    with pytest.raises(FileExistsError):
        run(example)

    assert (samples / dest).read_bytes() == before


@pytest.mark.usefixtures("samples")
def test_should_read_the_sheet_when_running_the_read_example() -> None:
    """Both result types read the first sheet or the named one."""
    frame = run(render("read-worksheet", source="in.xlsx"))["dataframe"]
    rows = run(
        render("read-worksheet", source="in.xlsx", result="read_sheet", sheet="Second")
    )["rows"]

    assert frame.rows() == [(1, 2)]
    assert rows == [["c", "d"], [3, 4]]


# ///////////////////////////////////////////////////////////////
# TESTS — live Excel examples, against a COM double
# ///////////////////////////////////////////////////////////////


@pytest.mark.skipif(sys.platform != "win32", reason="ExcelApp is Windows-only")
@pytest.mark.parametrize(
    ("mode", "running", "quits"),
    [
        ("dispatch", True, 1),
        ("attach", True, 0),
        ("auto", True, 0),
        ("auto", False, 1),
    ],
)
def test_should_only_quit_its_own_excel_when_running_the_session_example(
    monkeypatch: pytest.MonkeyPatch,
    capsys: pytest.CaptureFixture[str],
    mode: str,
    running: bool,
    quits: int,
) -> None:
    """The notes about ownership must hold for the code they describe."""
    from ezxl.core import _excel_app

    app = MagicMock()
    workbook = app.Workbooks.Open.return_value
    workbook.Name = "sample.xlsx"
    app.Workbooks.Count = 1
    app.Workbooks.return_value = workbook
    workbook.Sheets.return_value.Name = "Sheet1"
    workbook.Sheets.return_value.Range.return_value.Value = "hello"
    win32 = MagicMock()
    win32.DispatchEx.return_value = app
    win32.GetActiveObject.return_value = app
    if not running:
        win32.GetActiveObject.side_effect = OSError("no running instance")
    monkeypatch.setattr(_excel_app, "win32", win32)

    run(render("excel-session", mode=mode))

    assert capsys.readouterr().out.splitlines()[-1] == "hello"
    assert app.Quit.call_count == quits


# ///////////////////////////////////////////////////////////////
# TESTS — escaping and browser parity
# ///////////////////////////////////////////////////////////////


def test_should_keep_the_exact_path_when_it_contains_special_characters() -> None:
    """A path typed by the reader stays one Python string."""
    tree = ast.parse(render("read-worksheet", source=HOSTILE))

    strings = [n.value for n in ast.walk(tree) if isinstance(n, ast.Constant)]
    assert strings == [HOSTILE]


@pytest.mark.skipif(shutil.which("node") is None, reason="requires Node.js")
def test_should_render_the_same_example_when_using_the_browser_script() -> None:
    """The page must show the examples tested above, not a variant."""
    cases = [
        (task, answers)
        for task in TASKS.values()
        for answers in [
            {},
            *({field["name"]: ""} for field in task["fields"]),
            *({field["name"]: HOSTILE} for field in task["fields"]),
            *(
                {field["name"]: choice["value"]}
                for field in task["fields"]
                for choice in field.get("choices", [])
            ),
            {"visible": False},
        ]
    ]
    script = ROOT / "docs/javascripts/example-generator.js"
    harness = """
        const { readFileSync } = require("node:fs");
        const { runInThisContext } = require("node:vm");
        globalThis.document$ = { subscribe() {} };
        runInThisContext(readFileSync(process.argv[1], "utf8"));
        const cases = JSON.parse(readFileSync(0, "utf8"));
        const rendered = cases.map(([task, answers]) => renderExample(task, answers));
        process.stdout.write(JSON.stringify(rendered));
    """

    result = subprocess.run(  # noqa: S603
        ["node", "-e", harness, str(script)],  # noqa: S607
        input=json.dumps(cases),
        capture_output=True,
        encoding="utf-8",
        check=True,
    )

    expected = [WIDGETS["render_example"](task, answers) for task, answers in cases]
    assert json.loads(result.stdout) == expected
