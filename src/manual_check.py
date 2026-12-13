"""
Create an Excel sheet with a random text sample for blind manual labeling.

Usage (from project root):
    python src/cek_manual.py                      50 texts, seed 42
    python src/cek_manual.py --jumlah 80 --seed 7

Output in data/annotated/cek_manual/:
    lembar_label_<n>_seed<seed>.xlsx   to be filled manually; contains only number and text
    kunci_<n>_seed<seed>.csv           mapping from number to text_id; do not open before finishing

Existing files are not overwritten so manual entries are not lost.
"""

import argparse
import csv
import random
import sys

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.worksheet.datavalidation import DataValidation

from trial_annotation_llm import LABELS, ROOT, load_rows

OUT_DIR = ROOT / "data/annotated/cek_manual"
CHOICES = LABELS + ["needs_review"]

GUIDE = [
    ["Label", "Use when", "Do not use when"],
    ["frustration", "Writer faces an obstacle/failure on their own goal AND shows frustration, fatigue, or giving up",
     "Only misunderstanding; anger at others without an obstacle"],
    ["anxiety", "Writer worries about consequences that have not happened yet (grades, exam, demo, deadline)",
     "An ongoing obstacle with frustration"],
    ["confusion", "Writer does not understand information, an explanation, instruction, or event",
     "Torn between choices; frustration is dominant"],
    ["curiosity", "Writer wants to explore further AND there is a written marker of interest",
     "Plain questions, commands, factual questions"],
    ["enjoyment", "Writer is happy or enjoying an activity WHILE doing it",
     "Happy about a result, relieved, proud, praising an outcome"],
    ["boredom", "Writer expresses boredom or monotony about a repetitive or unengaging activity",
     "Tired because of an obstacle; not understanding"],
    ["neutral", "Text is clear but there is no evidence for any of the six labels above", "Text is unclear"],
    ["needs_review", "Unreadable, ambiguous, or two labels are equally strong", ""],
    ["", "", ""],
    ["Checking order", "frustration → anxiety → confusion → curiosity → enjoyment → boredom → neutral. "
                       "Stop at the first match.", ""],
    ["Remember", "Label the emotion WRITTEN in the text, not a guess about how the writer feels.", ""],
]


def style(sheet, widths):
    for column, width in widths.items():
        sheet.column_dimensions[column].width = width
    for row in sheet.iter_rows():
        for cell in row:
            cell.alignment = Alignment(wrap_text=True, vertical="top")
    for cell in sheet[1]:
        cell.font = Font(bold=True)
        cell.fill = PatternFill("solid", fgColor="DDEBF7")
    sheet.freeze_panes = "A2"


def main():
    sys.stdout.reconfigure(encoding="utf-8")
    ap = argparse.ArgumentParser(description="Manual labeling sheet")
    ap.add_argument("--jumlah", type=int, default=50)
    ap.add_argument("--seed", type=int, default=42)
    args = ap.parse_args()

    rows = load_rows()
    if not 1 <= args.jumlah <= len(rows):
        raise SystemExit(f"--jumlah must be 1 to {len(rows)}")
    name = f"{args.jumlah}_seed{args.seed}"
    sheet_path = OUT_DIR / f"lembar_label_{name}.xlsx"
    key_path = OUT_DIR / f"kunci_{name}.csv"
    if sheet_path.exists():
        raise SystemExit(f"Already exists, not overwritten: {sheet_path}")
    sample = random.Random(args.seed).sample(rows, args.jumlah)

    wb = Workbook()
    ws = wb.active
    ws.title = "Fill here"
    ws.append(["No", "Text", "Your label", "Notes (optional)"])
    for number, row in enumerate(sample, 1):
        ws.append([number, row["raw_text"], None, None])
        ws.cell(number + 1, 2).data_type = "s"  # prevent text starting with '=' being read as formula
    dropdown = DataValidation(type="list", formula1=f'"{",".join(CHOICES)}"', allow_blank=True,
                              showErrorMessage=True, error="Choose from list.")
    ws.add_data_validation(dropdown)
    dropdown.add(f"C2:C{args.jumlah + 1}")
    style(ws, {"A": 6, "B": 90, "C": 18, "D": 35})

    guide = wb.create_sheet("Guide")
    for line in GUIDE:
        guide.append(line)
    style(guide, {"A": 18, "B": 75, "C": 50})

    OUT_DIR.mkdir(parents=True, exist_ok=True)
    wb.save(sheet_path)
    with open(key_path, "w", encoding="utf-8-sig", newline="") as f:
        writer = csv.writer(f)
        writer.writerow(["no", "text_id"])
        writer.writerows((number, row["text_id"]) for number, row in enumerate(sample, 1))
    print(f"Sheet: {sheet_path}\nKey  : {key_path}")


if __name__ == "__main__":
    main()
