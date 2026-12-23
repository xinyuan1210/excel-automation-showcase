"""Merge multiple worksheets from an Excel workbook into one consolidated table."""

import argparse
from pathlib import Path
from openpyxl import load_workbook, Workbook


def merge_sheets(input_path: Path, output_path: Path) -> int:
    src = load_workbook(input_path, data_only=True)
    dst = Workbook()
    ws_out = dst.active
    ws_out.title = "Merged"

    header_written = False
    total_rows = 0

    for sheet_name in src.sheetnames:
        ws = src[sheet_name]
        rows = list(ws.iter_rows(values_only=True))
        if not rows:
            continue
        header, body = rows[0], rows[1:]
        if not header_written:
            ws_out.append(["source_sheet", *header])
            header_written = True
        for row in body:
            if any(v is not None for v in row):
                ws_out.append([sheet_name, *row])
                total_rows += 1

    output_path.parent.mkdir(parents=True, exist_ok=True)
    dst.save(output_path)
    return total_rows


def main() -> None:
    parser = argparse.ArgumentParser(description="Merge all worksheets in an .xlsx file.")
    parser.add_argument("--input", required=True, type=Path, help="Input .xlsx file path")
    parser.add_argument("--output", required=True, type=Path, help="Output .xlsx file path")
    args = parser.parse_args()
    count = merge_sheets(args.input, args.output)
    print(f"Merged {count} data rows into {args.output}")


if __name__ == "__main__":
    main()
