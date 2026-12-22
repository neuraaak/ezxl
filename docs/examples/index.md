# Examples

Copy-paste-ready examples for the most common EzXl scenarios.

!!! tip "🚀 Assumption"
    All examples assume the package is already installed in the current environment.

## 🧩 Build your own example

Pick a task and adjust its options, then copy the code. The defaults are the
ones of the ezxl functions; an option left at its default is not written out.

--8<-- "includes/example-generator.md"

## 🧭 Choosing a session mode

| Mode | Gets | Quits Excel on exit |
| ---- | ---- | ------------------- |
| `"dispatch"` | A private, newly started instance | Yes — it started it |
| `"attach"` | The running instance, or `ExcelNotAvailableError` | No |
| `"auto"` | The running instance if there is one, a private one otherwise | Only if it started it |

!!! warning "Driving the Excel someone has open"
    Use `"attach"` or `"auto"` for that, never `"dispatch"` — it always starts
    its own process. A session only ever quits an instance it started, so an
    Excel window the user opened keeps running, with its unsaved work, on
    both context-manager exit and an explicit `quit()`.

```python
from ezxl import ExcelApp

# Work with whatever Excel the user has open, else start one.
with ExcelApp(mode="auto") as xl:
    workbook = xl.workbook()        # their active workbook, if any
    print(workbook.name)
```

## 🚀 Open a workbook and read a range

```python
from ezxl import ExcelApp

with ExcelApp(mode="dispatch", visible=False) as xl:
    workbook = xl.open("C:/reports/sales_2026.xlsx")
    sheet = workbook.sheet("Q1")
    rows = sheet.used_range.values
    print(rows[0])
    print(len(rows) - 1)
```

## 💡 Attach to a running Excel instance

```python
from ezxl import ExcelApp, WorkbookNotFoundError

with ExcelApp(mode="attach") as xl:
    try:
        workbook = xl.workbook("budget_2026.xlsx")
    except WorkbookNotFoundError:
        print("budget_2026.xlsx is not open.")
        raise

    actuals = workbook.sheet("Actuals")
    actuals.cell("B2").value = 145_000
    actuals.cell("B3").formula = "=B2*1.1"
    workbook.save()
```

## 💡 Execute a ribbon command

```python
from ezxl import ExcelApp

with ExcelApp(mode="attach") as xl:
    xl.gui.ribbon.execute("FileSave")
    print(xl.gui.ribbon.is_enabled("Paste"))
    print(xl.gui.ribbon.is_pressed("Bold"))
```

## 💡 Navigate Backstage with pywinauto

```python
from ezxl import ExcelApp, GUIProxy
from ezxl.gui.pywinauto import PywinautoBackstageBackend

with ExcelApp(mode="attach") as xl:
    backstage_nav = PywinautoBackstageBackend(hwnd=xl.hwnd, locale="fr")
    gui = GUIProxy(xl, backstage_nav=backstage_nav)

    gui.backstage.save_as(path="C:/reports/budget_2026_final.xlsx")

    if gui.backstage_nav is not None:
        gui.backstage_nav.open_save_as_panel()
        gui.backstage_nav.open_options()
```

## 💡 Convert xlsx to csv without Excel

```python
from ezxl import read_excel, xlsx_to_csv

xlsx_to_csv(
    source="C:/data/transactions_2026.xlsx",
    dest="C:/output/transactions_2026.csv",
    sheet="Transactions",
)

dataframe = read_excel("C:/data/transactions_2026.xlsx", sheet="Transactions")
print(dataframe.shape)
```

## 💡 Format a closed workbook

```python
from ezxl import ExcelFormatter

(
    ExcelFormatter("C:/output/report_2026.xlsx")
    .column_width("A", 25)
    .row_height(1, 28)
    .font("A1:C1", bold=True, size=12, color="FFFFFF")
    .fill("A1:C1", "2E4F8A")
    .align("A1:C1", horizontal="center", vertical="center")
    .border("A1:C50", style="thin")
    .save("C:/output/report_2026_formatted.xlsx")
)
```
