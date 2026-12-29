"""Grinding machines (SG-1 .. SG-8, WMW-1, WMW-2, CLG-2) - extraction + operator analysis.
All the heavy lifting lives in extractor_core.py (shared with the heading-machine extractor)."""
from io import BytesIO

import pandas as pd

from extractor_core import (SKIP_SUNDAYS, scan_months, analyse_operators, clean_name_for, extract_rows,
                            write_analysis_sheets)

GRINDING_MACHINES = [
    "SG-1", "SG-2", "SG-3", "SG-4", "SG-5", "SG-6", "SG-7", "SG-8",
    "WMW-1", "WMW-2", "CLG-2",
]


def process_grinding_excel(file, months=None):
    """months = optional list such as ['2026-10', '2026-11'] to report only those months."""
    df = extract_rows(file, GRINDING_MACHINES, skip_sundays=SKIP_SUNDAYS, months=months)
    warnings = df.attrs.get("warnings", [])
    analysis = analyse_operators(df, GRINDING_MACHINES)
    df.insert(df.columns.get_loc("Operator") + 1, "Operator_Clean",
              df["Operator"].map(lambda n: clean_name_for(analysis, n)))

    output = BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name="Grinding_Data", index=False)
        write_analysis_sheets(writer, df, analysis, GRINDING_MACHINES)
    output.seek(0)
    output.warnings = warnings          # shown on the website (unreadable dates, duplicate dates)
    return output


if __name__ == "__main__":
    import sys

    if len(sys.argv) < 2:
        print("Usage: python grinding_parser.py input.xlsx [output.xlsx]")
        raise SystemExit(1)

    src = sys.argv[1]
    dst = sys.argv[2] if len(sys.argv) > 2 else "grinding_data.xlsx"
    with open(dst, "wb") as f:
        f.write(process_grinding_excel(src).getvalue())
    print(f"Saved {dst}")
