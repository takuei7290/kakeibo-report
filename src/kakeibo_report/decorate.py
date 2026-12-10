from openpyxl.workbook import Workbook

DATE_FORMAT = "yyyy/mm/dd"


def style_sheets(wb: Workbook) -> None:
    ws = wb["一覧"]
    for cell in ws["A"][1:]:
        cell.number_format = DATE_FORMAT
