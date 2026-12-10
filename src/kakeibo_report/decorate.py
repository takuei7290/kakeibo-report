from openpyxl.workbook import Workbook

DATE_FORMAT = "yyyy/mm/dd"
YEN_FORMAT = '"¥"#,##0'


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
