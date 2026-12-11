"""Independent openpyxl check for the structural-edit outputs.

Run after `node test/structural-ops.test.mjs`.
"""

from __future__ import annotations

from pathlib import Path

from openpyxl import load_workbook

output = Path(__file__).parent / "output"


def load(name: str):
    path = output / name
    assert path.exists(), f"missing {path}; run node test/structural-ops.test.mjs first"
    return load_workbook(path, data_only=False)


insert_row = load("struct-insert-row.xlsx")
sales = insert_row["Sales"]
assert sales["A2"].value == "Region"
assert sales["A3"].value is None
assert sales["A4"].value == "North"
assert sales["E4"].value == "=C4*D4"
assert sales.auto_filter.ref == "A2:G23"
assert sales.freeze_panes == "B3"
assert "A1:G1" in {str(item) for item in sales.merged_cells.ranges}
assert sales.tables["SalesTable"].ref == "A2:G23"
assert len(sales._charts) == 1
assert insert_row.defined_names["TotalSales"].attr_text == "Sales!$E$4:$E$23"
assert insert_row.calculation.fullCalcOnLoad is True

delete_row = load("struct-delete-row.xlsx")
sales = delete_row["Sales"]
assert sales["A3"].value == "South"
assert sales["E3"].value == "=C3*D3"
assert sales.tables["SalesTable"].ref == "A2:G21"
assert sales.auto_filter.ref == "A2:G21"

insert_col = load("struct-insert-col.xlsx")
sales = insert_col["Sales"]
assert sales["A2"].value == "Region"
assert sales["B2"].value is None
assert sales["C2"].value == "Product"
assert sales["F3"].value == "=D3*E3"
assert sales.auto_filter.ref == "A2:H22"
assert sales.tables["SalesTable"].ref == "A2:H22"
assert len(sales.tables["SalesTable"].tableColumns) == 8

delete_col = load("struct-delete-col.xlsx")
sales = delete_col["Sales"]
assert sales["C2"].value == "Unit price"
assert sales["D3"].value == "=#REF!*C3"
assert sales["D3"].data_type == "f"
assert sales.tables["SalesTable"].ref == "A2:F22"

delete_title = load("struct-delete-title.xlsx")
sales = delete_title["Sales"]
assert sales["A1"].value == "Region"
assert len(sales.merged_cells.ranges) == 0
assert sales.auto_filter.ref == "A1:G21"

multi = load("struct-multi.xlsx")
sales = multi["Sales"]
assert sales["A3"].value == "Added"
assert sales["A5"].value == "North"
assert sales["E5"].value == "=C5*D5"
assert sales.tables["SalesTable"].ref == "A2:G23"

print(
    "structural openpyxl validation passed:",
    {
        "files": 6,
        "insert_row_table": "A2:G23",
        "charts": len(insert_row["Sales"]._charts),
    },
)
