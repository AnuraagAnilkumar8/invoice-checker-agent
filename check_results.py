"""Compare results.xlsx with answer_key.csv.

Run this after invoice_checker.py. It shows which planted mistakes were
caught, which were missed, and anything flagged that was not planted.
"""

import csv
import sys
from pathlib import Path

from openpyxl import load_workbook

BASE_DIR = Path(__file__).parent

# Words in the answer key -> words the Status column must contain
EXPECTED_STATUS = {
    "total does not match": "total should be",
    "GST calculated at wrong rate": "GST should be",
    "duplicate invoice number": "duplicate invoice number",
    "missing vendor GSTIN": "GSTIN is missing",
    "date in the future": "date is in the future",
}


def expected_text(planted):
    """Return the status text we expect for one planted problem."""
    for key_words, status_words in EXPECTED_STATUS.items():
        if key_words in planted:
            return status_words
    sys.exit(f"Unknown problem in answer_key.csv: {planted}")


def main():
    results_file = BASE_DIR / "results.xlsx"
    if not results_file.exists():
        sys.exit("results.xlsx not found. Run invoice_checker.py first.")

    rows = load_workbook(results_file)["Invoices"].iter_rows(min_row=2, values_only=True)
    statuses = {row[0]: row[-1] for row in rows}  # file name -> Status
    with open(BASE_DIR / "answer_key.csv", newline="", encoding="utf-8-sig") as file:
        answers = {row["file"]: row["planted_problem"] for row in csv.DictReader(file)}

    planted = caught = clean_ok = 0
    for name, problem in answers.items():
        status = statuses.get(name, "not in results.xlsx")
        if problem == "none":
            clean_ok += status == "OK"
            verdict = "ok" if status == "OK" else "EXTRA"
        else:
            planted += 1
            found = expected_text(problem) in status
            caught += found
            # A caught mistake with a second problem beside it needs a look too
            verdict = "MISSED" if not found else "CAUGHT+EXTRA" if ";" in status else "CAUGHT"
        print(f"{verdict:<13}{name}  {'' if status == 'OK' else status}")

    print(f"\nPlanted mistakes caught: {caught} of {planted}")
    print(f"Other invoices marked OK: {clean_ok} of {len(answers) - planted}")
    print("Look at every MISSED or EXTRA line and open that PDF to see who is right.")


if __name__ == "__main__":
    main()
