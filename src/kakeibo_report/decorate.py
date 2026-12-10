from openpyxl.chart import BarChart, PieChart, Reference
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Font, PatternFill
from openpyxl.workbook import Workbook

DATE_FORMAT = "yyyy/mm/dd"
YEN_FORMAT = '"¥"#,##0'
HEADER_FONT = Font(bold=True, color="FFFFFF")
HEADER_FILL = PatternFill(fill_type="solid", fgColor="4472C4")
OVER_FONT = Font(color="9C0006")
OVER_FILL = PatternFill(bgColor="FFC7CE")
COLUMN_WIDTHS = {
    "一覧": {"A": 12, "B": 10, "C": 12, "D": 20},
    "カテゴリ別": {"A": 10, "B": 12},
    "月別": {"A": 10, "B": 12, "C": 12, "D": 12},
}


def style_sheets(wb: Workbook) -> None:
    ws = wb["一覧"]
    for cell in ws["A"][1:]:
        cell.number_format = DATE_FORMAT
    for cell in ws["C"][1:]:
        cell.number_format = YEN_FORMAT
    for name in ["カテゴリ別", "月別"]:
        ws = wb[name]
        for row in ws.iter_rows(min_row=2, min_col=2):
            for cell in row:
                cell.number_format = YEN_FORMAT
    for ws in wb.worksheets:
        for cell in ws[1]:
            cell.font = HEADER_FONT
            cell.fill = HEADER_FILL
    for name, widths in COLUMN_WIDTHS.items():
        ws = wb[name]
        for col, width in widths.items():
            ws.column_dimensions[col].width = width


def add_charts(wb: Workbook) -> None:
    ws = wb.create_sheet("グラフ")
    src = wb["カテゴリ別"]
    data = Reference(src, min_col=2, min_row=1, max_row=src.max_row)
    cats = Reference(src, min_col=1, min_row=2, max_row=src.max_row)
    pie = PieChart()
    pie.title = "カテゴリ別"
    pie.add_data(data, titles_from_data=True)
    pie.set_categories(cats)
    ws.add_chart(pie, "A1")

    src = wb["月別"]
    data = Reference(
        src, min_col=2, max_col=src.max_column, min_row=1, max_row=src.max_row
    )
    cats = Reference(src, min_col=1, min_row=2, max_row=src.max_row)
    bar = BarChart()
    bar.title = "月別"
    bar.add_data(data, titles_from_data=True)
    bar.set_categories(cats)
    bar.x_axis.delete = False
    bar.y_axis.delete = False
    ws.add_chart(bar, "A17")


def highlight_over_budget(wb: Workbook, budget: dict[str, int]) -> None:
    ws = wb["月別"]
    for row in ws.iter_rows(min_row=2):
        name = row[0].value
        if name not in budget:
            continue
        rng = f"{row[1].coordinate}:{row[-1].coordinate}"
        rule = CellIsRule(
            operator="greaterThan",
            formula=[budget[name]],
            font=OVER_FONT,
            fill=OVER_FILL,
        )
        ws.conditional_formatting.add(rng, rule)
