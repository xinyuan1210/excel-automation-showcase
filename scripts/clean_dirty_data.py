"""Clean common spreadsheet messiness: extra whitespace, duplicate rows, and numeric strings."""

import argparse
import re
from pathlib import Path
from openpyxl import load_workbook, Workbook


def clean_cell(value):
    if isinstance(value, str):
        cleaned = re.sub(r"\s+", " ", value).strip()
        # Convert comma-separated numbers / NT$ amounts if cleanly parseable
        num_candidate = cleaned.replace("NT$", "").replace("$", "").replace(",", "").strip()
        if re.fullmatch(r"-?\d+(\.\d+)?", num_candidate):
            return float(num_candidate) if "." in num_candidate else int(num_candidate)
        return cleaned
    return value


def clean_workbook(input_path: Path, output_path: Path) -> tuple[int, int]:
    wb = load_workbook(input_path, data_only=True)
    ws = wb.active
    rows = list(ws.iter_rows(values_only=True))
    if not rows:
        return 0, 0

    header = [clean_cell(c) for c in rows[0]]
    seen = set()
    kept_rows = []
    removed_dupes = 0

    for row in rows[1:]:
        cleaned_row = tuple(clean_cell(c) for c in row)
        if not any(v not in (None, "") for v in cleaned_row):
            continue
        if cleaned_row in seen:
            removed_dupes += 1
            continue
        seen.add(cleaned_row)
        kept_rows.append(cleaned_row)

    out_wb = Workbook()
    out_ws = out_wb.active
    out_ws.title = "Cleaned"
    out_ws.append(header)
    for r in kept_rows:
        out_ws.append(list(r))

    output_path.parent.mkdir(parents=True, exist_ok=True)
    out_wb.save(output_path)
    return len(kept_rows), removed_dupes


def main() -> None:
    parser = argparse.ArgumentParser(description="Clean dirty Excel data and remove duplicates.")
    parser.add_argument("--input", required=True, type=Path)
    parser.add_argument("--output", required=True, type=Path)
    args = parser.parse_args()
    kept, removed = clean_workbook(args.input, args.output)
    print(f"Saved {kept} cleaned rows (removed {removed} duplicates) to {args.output}")


if __name__ == "__main__":
    main()
