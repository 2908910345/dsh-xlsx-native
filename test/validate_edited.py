"""Open the plugin's edited output with openpyxl and verify fidelity.

This is the independent check: the plugin's own validator must not be the only
thing that says the file is still a valid workbook.
"""

from __future__ import annotations

import sys
from pathlib import Path

from openpyxl import load_workbook

path = Path(__file__).parent / "output" / "edited-rich.xlsx"
assert path.exists(), path
wb = load_workbook(path, data_only=False)

assert wb.sheetnames == ["Sales", "Report", "Styled", "Dashboard", "Data", "SalesChart"], wb.sheetnames
sales = wb["Sales"]
assert sales["C3"].value == 100
assert sales["D3"].value == 2
assert sales["E3"].value == "=C3*D3"
assert sales["F3"].value.strftime("%Y-%m-%d") == "2026-06-01"
assert abs(sales["G3"].value - 0.42) < 1e-9
assert sales["G3"].number_format == "0.0%"
assert sales.freeze_panes == "C4"
assert sales.auto_filter.ref == "A2:G22"
assert sales.column_dimensions["H"].width == 20
assert sales.row_dimensions[23].height == 24
assert str(sales["A1"].fill.fgColor.rgb).endswith("1F6FEB")
assert sales["A1"].font.bold is True
assert "A24:B24" in {str(item) for item in sales.merged_cells.ranges}

assert len(sales.conditional_formatting) >= 2
assert len(sales.data_validations.dataValidation) == 1
assert len(sales.tables) == 1
assert "E3:E22" in sales.tables["SalesTable"].ref or sales.tables["SalesTable"].ref == "A2:G22"
assert len(sales._charts) == 1
assert len(sales._images) == 1
assert sales["A2"].comment is not None
assert sales["A2"].hyperlink.target == "https://example.com/report"

report = wb["Report"]
assert report["A1"].value == "Name"
assert report["B2"].value == 42
assert report["A1"].font.bold is True
assert report["A1"].fill.fgColor.rgb.endswith("FFF2CC")
assert report["B3"].value == "=B2*2"

styled = wb["Styled"]
assert styled.sheet_state == "visible"
assert styled.column_dimensions["D"].hidden is True
assert styled.row_dimensions[8].hidden is True
assert styled["E7"].value.strftime("%Y-%m-%d %H:%M") == "2026-12-10 15:30"
assert styled["E11"].data_type == "e"
assert "Rich" in str(styled["E12"].value)

data = wb["Data"]
assert data.sheet_state == "hidden"

assert wb.defined_names["EditedRange"].attr_text == "Sales!$C$3:$D$3"
assert wb.defined_names["TotalSales"].attr_text == "Sales!$E$3:$E$22"
assert wb.calculation.fullCalcOnLoad is True
assert wb.calculation.forceFullCalc is True

print(
    "openpyxl validation passed:",
    {
        "sheets": wb.sheetnames,
        "charts": len(sales._charts),
        "images": len(sales._images),
        "tables": len(sales.tables),
        "validations": len(sales.data_validations.dataValidation),
        "conditional_formatting": len(sales.conditional_formatting),
        "merged": len(sales.merged_cells.ranges),
    },
)
