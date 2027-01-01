---
hide:
  - navigation
  - toc
---

<div class="ez-hero" markdown>

![](assets/branding/logo.svg){ .ez-hero__logo width="128" }

# EzXl

Automate the Excel you have open. Convert and format workbooks without it.
{ .ez-hero__tagline }

[Get started](getting-started.md){ .md-button .md-button--primary }
[Build an example](examples/index.md#build-your-own-example){ .md-button }

<div class="ez-hero__flow" markdown>

1. [`sales.csv`](examples/index.md#build-your-own-example)
2. [`sales.xlsx`](concepts/index.md#why-closed-file-io-stays-separate)
3. [Formatted report](examples/index.md#format-a-closed-workbook)

</div>

</div>

--8<-- "includes/workflow-demo.md"

This script runs on any OS, without Excel. The files and output come from a real run.
{ .ez-demo__caption }

**EzXl** is a Windows-first Python library for live Excel automation, closed-file conversion, and workbook formatting.

[![PyPI version](https://img.shields.io/pypi/v/ezxl?style=flat&logo=pypi&logoColor=white&cacheSeconds=900)](https://pypi.org/project/ezxl/)
[![Python versions](https://img.shields.io/badge/python-3.13%20%7C%203.14%20%7C%203.15-blue?style=flat&logo=python&logoColor=white&cacheSeconds=900)](https://pypi.org/project/ezxl/)
[![PyPI status](https://img.shields.io/pypi/status/ezxl?style=flat&logo=pypi&logoColor=white&cacheSeconds=900)](https://pypi.org/project/ezxl/)
[![License](https://img.shields.io/badge/license-MIT-green?style=flat&logo=github&logoColor=white&cacheSeconds=900)](https://github.com/neuraaak/ezxl/blob/main/LICENSE)
[![CI](https://img.shields.io/github/actions/workflow/status/neuraaak/ezxl/01-ci.yml?style=flat&label=ci&logo=githubactions&logoColor=white&cacheSeconds=900)](https://github.com/neuraaak/ezxl/actions/workflows/01-ci.yml)
[![Docs](https://img.shields.io/badge/docs-GitHub%20Pages-blue?style=flat&logo=github&logoColor=white&cacheSeconds=900)](https://neuraaak.github.io/ezxl/)
[![uv](https://img.shields.io/badge/package%20manager-uv-DE5FE9?style=flat&logo=uv&logoColor=white&cacheSeconds=900)](https://github.com/astral-sh/uv)
[![linter](https://img.shields.io/badge/linter-ruff-D7FF64?style=flat&logo=ruff&logoColor=white&cacheSeconds=900)](https://github.com/astral-sh/ruff)
[![type checker](https://img.shields.io/badge/type%20checker-ty-261230?style=flat&logo=astral&logoColor=white&cacheSeconds=900)](https://github.com/astral-sh/ty)
[![tests](https://img.shields.io/badge/tests-pytest-0A9EDC?style=flat&logo=pytest&logoColor=white&cacheSeconds=900)](https://github.com/pytest-dev/pytest)

## 🚀 Quick start

=== "Live Excel session"

    === "uv"

        ```bash
        uv add ezxl
        uv run python .venv/Scripts/pywin32_postinstall.py -install
        ```

    === "pip"

        ```bash
        python -m venv .venv
        .venv\Scripts\activate
        pip install ezxl
        python .venv/Scripts/pywin32_postinstall.py -install
        ```

    ```python { .annotate }
    from ezxl import ExcelApp

    with ExcelApp(mode="dispatch", visible=False) as xl:
        workbook = xl.open("C:/reports/budget.xlsx")
        total = workbook.sheet("Summary").cell("B12").value  # (1)!
        print(total)
    ```

    1. Live COM automation requires Windows, Excel, and matching Python/Excel bitness.

=== "Closed-file I/O"

    ```python
    from ezxl import read_excel, xlsx_to_csv

    dataframe = read_excel("C:/reports/budget.xlsx", sheet="Summary")
    xlsx_to_csv("C:/reports/budget.xlsx", "C:/reports/budget.csv")
    print(dataframe.shape)
    ```

!!! tip "🚀 Fast path"
    Use the closed-file functions when you do not need a running Excel process.

## ✨ Key features

- Excel COM lifecycle management through `ExcelApp`, `WorkbookProxy`, and `SheetProxy`
- Three session modes — start a private instance (`dispatch`), drive the one already open (`attach`), or either (`auto`)
- Closed-file read and conversion flows through `polars`, `fastexcel`, and `xlsxwriter`
- Closed-file formatting through `ExcelFormatter` and `openpyxl`
- Swappable GUI surfaces through `GUIProxy` and backend protocols
- Optional GUI navigation helpers for pywinauto-backed keystrokes and Backstage access

## 📚 Documentation

<div class="grid cards" markdown>

- :material-rocket-launch: **[Getting started](getting-started.md)**

    ---

    Install ezxl and complete a first workbook read in a few minutes.

- :material-lightbulb-on: **[Concepts](concepts/index.md)**

    ---

    Design rationale behind the package split and backend strategy.

- :material-map: **[User guides](guides/index.md)**

    ---

    Task-oriented recipes for installation, development, and testing.

- :material-api: **[API reference](api/index.md)**

    ---

    Curated overview of the public Python API.

- :material-console: **[CLI reference](cli/index.md)**

    ---

    Command and option tables for the `ezxl` executable.

- :material-code-braces: **[Examples](examples/index.md)**

    ---

    An example generator and copy-paste-ready snippets.

- :material-graph: **[Architecture](architecture.md)**

    ---

    Generated import graph and structural overview.

- :material-shield-check: **[Coverage](coverage.md)**

    ---

    Coverage report page generated from `coverage.xml`.

- :material-history: **[Changelog](changelog.md)**

    ---

    Release notes generated from Conventional Commits.

</div>

## 📋 Requirements

- Python 3.13 or later
- Windows for COM automation and GUI helpers
- Microsoft Excel installed only for live COM scenarios
- Matching Python and Excel bitness for COM automation

## ⚖️ License

EzXl is distributed under the MIT license. See [LICENSE](https://github.com/neuraaak/ezxl/blob/main/LICENSE).
