"""Generate XLSX fixtures used by the plugin tests.

The fixtures deliberately contain features that generic spreadsheet libraries
often lose on save: charts, images, conditional formatting, data validation,
tables, comments, hyperlinks, defined names, merged cells, hidden sheets,
custom number formats and rich text.
"""

from __future__ import annotations

import datetime as dt
import os
from pathlib import Path

from openpyxl import Workbook
from openpyxl.cell.rich_text import CellRichText, TextBlock
from openpyxl.cell.text import InlineFont
from openpyxl.chart import BarChart, Reference
from openpyxl.chart.series import DataPoint
from openpyxl.comments import Comment
from openpyxl.drawing.image import Image as XLImage
from openpyxl.formatting.rule import ColorScaleRule, FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Protection, Side
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.workbook.defined_name import DefinedName

ROOT = Path(__file__).resolve().parent.parent
FIXTURES = ROOT / "test" / "fixtures"
FIXTURES.mkdir(parents=True, exist_ok=True)

THIN = Side(style="thin", color="FFBFBFBF")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)


def make_logo(path: Path) -> None:
    from PIL import Image, ImageDraw

    image = Image.new("RGBA", (160, 96), (0, 0, 0, 0))
    draw = ImageDraw.Draw(image)
    draw.rounded_rectangle((2, 2, 157, 93), radius=12, fill=(31, 111, 235, 255))
    draw.rectangle((18, 24, 142, 34), fill=(255, 255, 255, 235))
    draw.rectangle((18, 44, 142, 54), fill=(255, 255, 255, 175))
    draw.rectangle((18, 64, 96, 74), fill=(255, 255, 255, 120))
    image.save(path)


def build_rich() -> Workbook:
    wb = Workbook()
    wb.properties.title = "Rich XLSX fixture"
    wb.properties.creator = "dsh-xlsx-native tests"
    wb.properties.description = "Charts, images, tables, comments, validations and styles"

    ws = wb.active
    ws.title = "Sales"
    ws.sheet_properties.tabColor = "1F6FEB"

    ws.merge_cells("A1:G1")
    ws["A1"] = "Quarterly sales report"
    ws["A1"].font = Font(name="Arial", size=16, bold=True, color="FFFFFFFF")
    ws["A1"].fill = PatternFill("solid", fgColor="FF1F6FEB")
    ws["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 28
    for col in range(1, 8):
        cell = ws.cell(row=1, column=col)
        cell.fill = PatternFill("solid", fgColor="FF1F6FEB")

    headers = ["Region", "Product", "Units", "Unit price", "Total", "Date", "Share"]
    for index, header in enumerate(headers, start=1):
        cell = ws.cell(row=2, column=index, value=header)
        cell.font = Font(name="Arial", size=11, bold=True)
        cell.fill = PatternFill("solid", fgColor="FFDCE6F1")
        cell.border = BORDER
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[2].height = 30

    regions = ["North", "South", "East", "West"]
    products = ["Widget", "Gadget", "Gizmo"]
    for row in range(3, 23):
        offset = row - 3
        ws.cell(row=row, column=1, value=regions[offset % 4])
        ws.cell(row=row, column=2, value=products[offset % 3])
        ws.cell(row=row, column=3, value=10 + offset)
        ws.cell(row=row, column=4, value=12.5 + offset * 0.75).number_format = '"$"#,##0.00'
        ws.cell(row=row, column=5, value=f"=C{row}*D{row}").number_format = '#,##0.00'
        ws.cell(row=row, column=6, value=dt.date(2026, 1, 1) + dt.timedelta(days=offset * 7)).number_format = "yyyy-mm-dd"
        ws.cell(row=row, column=7, value=(offset + 1) / 20).number_format = "0.0%"
        for col in range(1, 8):
            ws.cell(row=row, column=col).border = BORDER

    table = Table(displayName="SalesTable", ref="A2:G22")
    table.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
    ws.add_table(table)
    ws.freeze_panes = "B3"
    ws.auto_filter.ref = "A2:G22"
    ws.column_dimensions["A"].width = 12
    ws.column_dimensions["B"].width = 14
    ws.column_dimensions["C"].width = 10
    ws.column_dimensions["D"].width = 13
    ws.column_dimensions["E"].width = 13
    ws.column_dimensions["F"].width = 13
    ws.column_dimensions["G"].width = 9

    ws["A2"].hyperlink = "https://example.com/report"
    ws["A2"].comment = Comment("Region used for the pivot source", "Analyst", width=220, height=90)
    ws["E2"].comment = Comment("Formula column; recalculated when the workbook opens", "Analyst")

    ws.conditional_formatting.add(
        "E3:E22",
        ColorScaleRule(start_type="min", start_color="FFF8696B", mid_type="percentile", mid_value=50,
                       mid_color="FFFFEB84", end_type="max", end_color="FF63BE7B"),
    )
    ws.conditional_formatting.add(
        "G3:G22",
        FormulaRule(formula=["G3>0.7"], fill=PatternFill("solid", fgColor="FFFFF2CC")),
    )

    validation = DataValidation(type="list", formula1='"North,South,East,West"', allow_blank=True)
    validation.promptTitle = "Region"
    validation.prompt = "Choose one of the four regions"
    ws.add_data_validation(validation)
    validation.add("A3:A22")

    chart = BarChart()
    chart.title = "Sales by row"
    chart.y_axis.title = "Total"
    chart.x_axis.title = "Row"
    data = Reference(ws, min_col=5, min_row=2, max_row=12)
    categories = Reference(ws, min_col=2, min_row=3, max_row=12)
    chart.add_data(data, titles_from_data=True)
    chart.set_categories(categories)
    chart.height = 7
    chart.width = 14
    ws.add_chart(chart, "I2")

    logo_path = FIXTURES / "logo.png"
    make_logo(logo_path)
    image = XLImage(str(logo_path))
    image.width = 160
    image.height = 96
    ws.add_image(image, "I20")

    ws2 = wb.create_sheet("Styled")
    ws2.sheet_view.showGridLines = False
    ws2.sheet_properties.tabColor = "2DA44E"
    ws2["A1"] = "Style matrix"
    ws2["A1"].font = Font(name="Arial", size=14, bold=True)
    ws2.merge_cells("A1:F2")
    ws2["A1"].alignment = Alignment(horizontal="left", vertical="center")

    styles = [
        ("Bold", {"font": Font(bold=True)}),
        ("Italic", {"font": Font(italic=True)}),
        ("Underline", {"font": Font(underline="single")}),
        ("Strike", {"font": Font(strike=True)}),
        ("Red", {"font": Font(color="FFC00000")}),
        ("Fill", {"fill": PatternFill("solid", fgColor="FFFFF2CC")}),
        ("Border", {"border": Border(left=Side(style="medium", color="FF1F6FEB"), right=THIN,
                                      top=THIN, bottom=Side(style="double", color="FF2DA44E"))}),
        ("Center", {"alignment": Alignment(horizontal="center", vertical="center")}),
        ("Rotate", {"alignment": Alignment(text_rotation=45)}),
        ("Indent", {"alignment": Alignment(indent=2)}),
        ("Wrap", {"alignment": Alignment(wrap_text=True)}),
    ]
    ws2["A4"] = "Item"
    ws2["B4"] = "Example"
    ws2["C4"] = "Note"
    for cell in ("A4", "B4", "C4"):
        ws2[cell].font = Font(bold=True)
        ws2[cell].fill = PatternFill("solid", fgColor="FFE8F0FE")
    for index, (label, style) in enumerate(styles, start=5):
        ws2.cell(row=index, column=1, value=label)
        target = ws2.cell(row=index, column=2, value=f"{label} sample")
        if "font" in style:
            target.font = style["font"]
        if "fill" in style:
            target.fill = style["fill"]
        if "border" in style:
            target.border = style["border"]
        if "alignment" in style:
            target.alignment = style["alignment"]
        ws2.cell(row=index, column=3, value=f"row {index}")

    ws2["E4"] = "Typed values"
    ws2["E4"].font = Font(bold=True)
    ws2["E5"] = 1234.5678
    ws2["E5"].number_format = '#,##0.00'
    ws2["E6"] = 0.1234
    ws2["E6"].number_format = "0.00%"
    ws2["E7"] = dt.datetime(2026, 12, 10, 15, 30, 0)
    ws2["E7"].number_format = "yyyy-mm-dd hh:mm"
    ws2["E8"] = dt.time(9, 45, 0)
    ws2["E8"].number_format = "hh:mm"
    ws2["E9"] = True
    ws2["E10"] = 1700000000
    ws2["E10"].number_format = "0"
    ws2["E11"].data_type = "e"
    ws2["E11"] = "#DIV/0!"
    ws2["E12"] = CellRichText(
        TextBlock(InlineFont(b=True, color="FF1F6FEB"), "Rich"),
        TextBlock(InlineFont(i=True), " text"),
        " plain",
    )
    ws2["E13"] = '00123'
    ws2["E13"].number_format = "@"
    ws2["E14"] = 0.5
    ws2["E14"].number_format = "[h]:mm:ss"
    ws2["E15"] = -42
    ws2["E15"].number_format = '#,##0;[Red](#,##0)'
    ws2["E16"] = "=SUM(E5:E6)"
    ws2["E16"].number_format = "0.00"

    ws2.column_dimensions["A"].width = 16
    ws2.column_dimensions["B"].width = 24
    ws2.column_dimensions["C"].width = 20
    ws2.column_dimensions["D"].width = 8
    ws2.column_dimensions["D"].hidden = True
    ws2.column_dimensions["E"].width = 28
    ws2.row_dimensions[2].height = 12
    ws2.row_dimensions[8].hidden = True
    ws2.row_dimensions[15].height = 32
    ws2.freeze_panes = "B5"

    ws3 = wb.create_sheet("Dashboard")
    ws3["A1"] = "Total"
    ws3["A1"].font = Font(bold=True, size=12)
    ws3["B1"] = "=SUM(Sales!E3:E22)"
    ws3["B1"].number_format = '#,##0.00'
    ws3["A3"] = "Rows"
    ws3["B3"] = "=COUNTA(Sales!A3:A22)"
    ws3["A5"] = "Region filter"
    ws3["B5"] = "North"
    ws3.column_dimensions["A"].width = 16
    ws3.column_dimensions["B"].width = 18

    ws4 = wb.create_sheet("Data")
    ws4.sheet_state = "hidden"
    ws4["A1"] = "id"
    ws4["B1"] = "value"
    for row in range(2, 32):
        ws4.cell(row=row, column=1, value=row - 1)
        ws4.cell(row=row, column=2, value=(row - 1) * 3.25)

    chartsheet = wb.create_chartsheet("SalesChart")
    chart2 = BarChart()
    chart2.title = "Chart sheet"
    chart2.add_data(Reference(ws, min_col=5, min_row=2, max_row=12), titles_from_data=True)
    chartsheet.add_chart(chart2)

    wb.defined_names.add(DefinedName("TotalSales", attr_text="Sales!$E$3:$E$22"))
    wb.defined_names.add(DefinedName("NorthOnly", attr_text="OFFSET(Sales!$A$3,0,0,20,7)"))
    wb.defined_names.add(DefinedName("LocalRate", attr_text="Sales!$D$2", localSheetId=0))

    return wb


def build_simple() -> Workbook:
    wb = Workbook()
    ws = wb.active
    ws.title = "Data"
    ws.append(["Name", "Qty", "Price", "Total"])
    for index in range(2, 12):
        ws.cell(row=index, column=1, value=f"Item {index - 1}")
        ws.cell(row=index, column=2, value=index - 1)
        ws.cell(row=index, column=3, value=2.5 * index)
        ws.cell(row=index, column=4, value=f"=B{index}*C{index}")
    return wb


def build_large(rows: int = 5000) -> Workbook:
    wb = Workbook(write_only=True)
    ws = wb.create_sheet("Large")
    ws.append(["id", "name", "value", "date"])
    for index in range(1, rows + 1):
        ws.append([index, f"row-{index}", index * 1.5, dt.date(2026, 1, 1) + dt.timedelta(days=index % 300)])
    return wb


def main() -> None:
    rich = build_rich()
    rich.save(FIXTURES / "rich.xlsx")

    simple = build_simple()
    simple.save(FIXTURES / "simple.xlsx")

    large = build_large()
    large.save(FIXTURES / "large.xlsx")

    # A macro-enabled byte-preservation fixture: copy rich.xlsx and add a fake
    # vbaProject part plus the content type and workbook relationship that a
    # real .xlsm carries. The plugin must keep these bytes untouched.
    import shutil
    import zipfile

    xlsm = FIXTURES / "macro.xlsm"
    shutil.copyfile(FIXTURES / "rich.xlsx", xlsm)
    vba = b"FAKE-VBA-PROJECT-BYTES-" + bytes(range(256)) * 8
    with zipfile.ZipFile(xlsm, "a", compression=zipfile.ZIP_DEFLATED) as archive:
        archive.writestr("xl/vbaProject.bin", vba)

    # Rewrite content types and workbook rels to declare the macro project.
    tmp = FIXTURES / "macro.tmp"
    with zipfile.ZipFile(xlsm, "r") as source, zipfile.ZipFile(tmp, "w", compression=zipfile.ZIP_DEFLATED) as target:
        for item in source.infolist():
            data = source.read(item.filename)
            if item.filename == "[Content_Types].xml":
                text = data.decode("utf-8")
                text = text.replace(
                    'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml',
                    'application/vnd.ms-excel.sheet.macroEnabled.main+xml',
                )
                text = text.replace(
                    "</Types>",
                    '<Override PartName="/xl/vbaProject.bin" '
                    'ContentType="application/vnd.ms-office.vbaProject"/></Types>',
                )
                data = text.encode("utf-8")
            elif item.filename == "xl/_rels/workbook.xml.rels":
                text = data.decode("utf-8")
                text = text.replace(
                    "</Relationships>",
                    '<Relationship Id="rIdVba" '
                    'Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject" '
                    'Target="vbaProject.bin"/></Relationships>',
                )
                data = text.encode("utf-8")
            target.writestr(item, data)
    tmp.replace(xlsm)

    vbabytes = vba
    (FIXTURES / "vba.sha256").write_text(__import__("hashlib").sha256(vbabytes).hexdigest(), encoding="utf-8")
    print("fixtures written to", FIXTURES)


if __name__ == "__main__":
    main()
