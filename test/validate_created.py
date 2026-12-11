"""Independent openpyxl check for xlsx_create output.

Run after `node test/create.test.mjs`.
"""

from __future__ import annotations

from pathlib import Path

from openpyxl import load_workbook

output = Path(__file__).parent / "output" / "create"
report_path = output / "report.xlsx"
assert report_path.exists(), f"missing {report_path}; run node test/create.test.mjs first"

wb = load_workbook(report_path)
assert wb.sheetnames == ["Report", "Data"], wb.sheetnames
report = wb["Report"]
assert report["A1"].value == "Region"
assert report["B2"].value == 10
assert report["C2"].value == "=B2*2"
assert report["A1"].font.bold is True
assert str(report["A1"].fill.fgColor.rgb).endswith("1F6FEB")
assert report.freeze_panes == "A2"
assert report.auto_filter.ref == "A1:C4"
assert report.column_dimensions["A"].width == 18
assert report.row_dimensions[1].height == 24
assert wb.defined_names["Units"].attr_text == "Report!$B$2:$B$4"
assert wb.calculation.fullCalcOnLoad is True

template = load_workbook(output / "template-edited.xlsx")
assert template["Sales"]["A1"].value == "Quarterly sales report 2027"
assert len(template["Sales"]._charts) == 1
assert template["Sales"]["B3"].value is not None

print("created workbook openpyxl validation passed:", {"sheets": wb.sheetnames})
