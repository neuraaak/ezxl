from pathlib import Path
from tempfile import mkdtemp

from ezxl import ExcelFormatter, csv_to_xlsx, read_sheet

folder = Path(mkdtemp(prefix="ezxl-demo-"))
source = folder / "sales.csv"
report = folder / "sales.xlsx"
source.write_text(
    "region,units,revenue\nNorth,120,18400\nSouth,95,14250\nWest,143,22100\n",
    encoding="utf-8",
)

csv_to_xlsx(source, report, sheet_name="Q1")

(
    ExcelFormatter(report)
    .column_width("A", 16)
    .font("A1:C1", bold=True, color="FFFFFF")
    .fill("A1:C1", "1D6F42")
    .align("B1:C1", horizontal="right")
    .save()
)

for row in read_sheet(report, sheet="Q1"):
    print(row)
