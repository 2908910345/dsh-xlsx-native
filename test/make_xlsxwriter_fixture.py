"""Generate an XlsxWriter fixture (shared strings, different style layout)."""

from __future__ import annotations

import datetime as dt
from pathlib import Path

import xlsxwriter

ROOT = Path(__file__).resolve().parent.parent
FIXTURES = ROOT / "test" / "fixtures"
LOGO = FIXTURES / "logo.png"


def main() -> None:
    path = FIXTURES / "xlsxwriter.xlsx"
    wb = xlsxwriter.Workbook(path)
    wb.set_properties({"title": "XlsxWriter fixture", "author": "dsh-xlsx-native tests"})
    wb.set_calc_mode("auto")

    header = wb.add_format({"bold": True, "bg_color": "#DCE6F1", "border": 1, "align": "center", "valign": "vcenter"})
    money = wb.add_format({"num_format": '"$"#,##0.00', "border": 1})
    date_fmt = wb.add_format({"num_format": "yyyy-mm-dd", "border": 1})
    percent = wb.add_format({"num_format": "0.0%", "border": 1})
    total = wb.add_format({"num_format": "#,##0.00", "border": 1, "bold": True})

    ws = wb.add_worksheet("Data")
    ws.set_tab_color("#1F6FEB")
    ws.set_column("A:A", 12)
    ws.set_column("B:B", 14)
    ws.set_column("C:G", 13)
    ws.write_row(0, 0, ["Region", "Product", "Units", "Price", "Total", "Date", "Share"], header)

    regions = ["North", "South", "East", "West"]
    products = ["Widget", "Gadget", "Gizmo"]
    for row in range(1, 21):
        ws.write_string(row, 0, regions[row % 4])
        ws.write_string(row, 1, products[row % 3])
        ws.write_number(row, 2, 10 + row)
        ws.write_number(row, 3, 12.5 + row, money)
        ws.write_formula(row, 4, f"=C{row + 1}*D{row + 1}", total)
        ws.write_datetime(row, 5, dt.datetime(2026, 2, 1) + dt.timedelta(days=row * 3), date_fmt)
        ws.write_number(row, 6, (row + 1) / 20, percent)

    ws.freeze_panes(1, 0)
    ws.autofilter("A1:G21")
    ws.merge_range("A23:B23", "Totals", header)
    ws.write_formula("C23", "=SUM(C2:C21)", total)
    ws.conditional_format("E2:E21", {"type": "3_color_scale"})
    ws.data_validation("A2:A21", {"validate": "list", "source": ["North", "South", "East", "West"]})
    ws.write_comment("A1", "Header comment from XlsxWriter", {"author": "Fixture"})
    ws.write_url("A25", "https://example.com/xlsxwriter", string="Project page")
    ws.insert_image("I2", str(LOGO), {"x_scale": 0.8, "y_scale": 0.8})

    chart = wb.add_chart({"type": "column"})
    chart.add_series({
        "name": "Total",
        "categories": "=Data!$B$2:$B$21",
        "values": "=Data!$E$2:$E$21",
    })
    chart.set_title({"name": "Totals"})
    ws.insert_chart("I12", chart)

    hidden = wb.add_worksheet("Hidden")
    hidden.write_row(0, 0, ["id", "value"])
    hidden.hide()

    wb.define_name("TotalSales", "=Data!$E$2:$E$21")
    wb.close()
    print("wrote", path)


if __name__ == "__main__":
    main()
