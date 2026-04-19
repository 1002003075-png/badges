from pathlib import Path
import json
import sys

from openpyxl import load_workbook


def compact(value, limit=80):
    if value is None:
        return None
    text = str(value)
    return text if len(text) <= limit else text[: limit - 3] + "..."


def main():
    if len(sys.argv) != 2:
        raise SystemExit("Usage: inspect_workbook.py <xlsx>")

    path = Path(sys.argv[1])
    wb = load_workbook(path, data_only=False, read_only=False)
    summary = []
    for ws in wb.worksheets:
        max_row = ws.max_row or 0
        max_column = ws.max_column or 0
        rows = []
        if max_row and max_column:
            rows = list(ws.iter_rows(min_row=1, max_row=min(max_row, 8), values_only=True))
        non_empty_rows = [
            [compact(cell) for cell in row]
            for row in rows
            if any(cell is not None for cell in row)
        ]
        summary.append(
            {
                "sheet": ws.title,
                "max_row": max_row,
                "max_column": max_column,
                "sample_rows": non_empty_rows[:6],
            }
        )

    print(json.dumps(summary, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
