"""Generate a clean free Lite monthly budget tracker Excel template."""

from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side


def build_lite_template(output_path: Path) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "收支明細"

    headers = ["日期", "類別", "項目", "類型", "金額 (NT$)", "備註"]
    ws.append(headers)

    header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True, size=11)
    thin = Side(border_style="thin", color="CCCCCC")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    for col_idx in range(1, len(headers) + 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = border

    sample_rows = [
        ["2026-12-01", "餐飲", "午餐便當", "支出", 110, ""],
        ["2026-12-02", "交通", "悠遊卡加值", "支出", 500, "捷運通勤"],
        ["2026-12-05", "兼職收入", "家教 / 補習班薪資", "收入", 6000, "範例資料"],
        ["2026-12-08", "日用品", "生活雜支", "支出", 320, ""],
    ]
    for r in sample_rows:
        ws.append(r)

    for row in ws.iter_rows(min_row=2, max_row=len(sample_rows) + 1, min_col=1, max_col=6):
        for cell in row:
            cell.border = border
        row[4].number_format = '#,##0'

    widths = [14, 12, 22, 10, 14, 24]
    for idx, w in enumerate(widths, start=1):
        ws.column_dimensions[chr(64 + idx)].width = w

    # Summary sheet
    ws_sum = wb.create_sheet("月度彙總")
    ws_sum.append(["指標", "金額 (NT$)"])
    ws_sum.append(["總收入", '=SUMIF(收支明細!D:D,"收入",收支明細!E:E)'])
    ws_sum.append(["總支出", '=SUMIF(收支明細!D:D,"支出",收支明細!E:E)'])
    ws_sum.append(["結餘", "=B2-B3"])

    for col_idx in (1, 2):
        cell = ws_sum.cell(row=1, column=col_idx)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center")
    for r in (2, 3, 4):
        ws_sum.cell(row=r, column=2).number_format = '#,##0'
    ws_sum.column_dimensions["A"].width = 16
    ws_sum.column_dimensions["B"].width = 18

    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)
    print(f"Saved Lite template to {output_path}")


if __name__ == "__main__":
    build_lite_template(Path(__file__).resolve().parent.parent / "samples" / "lite_budget_tracker.xlsx")
