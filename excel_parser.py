"""Heading machines (HD-20 .. HD-08) - extraction, targets / utilisation, and operator analysis.
The extraction and the operator analysis live in extractor_core.py (shared with the grinding extractor)."""
from io import BytesIO

import numpy as np
import pandas as pd

from extractor_core import (ALL_MONTHS, SKIP_SUNDAYS, analyse_operators, clean_name_for, extract_rows, month_of,
                            scan_months, write_analysis_sheets)

# machines in the order they appear in the sheet
HD_MACHINES = ["HD-20", "HD-16", "HD-15", "HD-14", "HD-13", "HD-12", "HD-09", "HD-08"]

# Names that should be counted under another name (spelling in the sheet -> name you want).
# "CP" is the short form of Chandra Prakash. Add more lines here if you spot others in the
# Name_Mapping sheet.
HD_ALIASES = {
    "cp": "Chandra Prakash",
    "padam chadnd": "Padam Jain",     # same person, different spelling
    "padam chand": "Padam Jain",
    "pramod": "Promod Gaur",           # same person, different spelling
    "promod": "Promod Gaur",
    "pramod gaur": "Promod Gaur",
    "promod gaur": "Promod Gaur",
    "promod kumar": "Promod Gaur",
    "pramod kumar": "Promod Gaur",
    "promod kkumar": "Promod Gaur",
    "paramod": "Promod Gaur",
    "dilip singh": "Dilip Kumar",      # same person
    "dilip kumar": "Dilip Kumar",
    "dilipkumar": "Dilip Kumar",
    "pomod gaur": "Promod Gaur",
}

TARGET_MAP = {
    'HD-20': 15600, 'HD-16': 17499, 'HD-15': 17499,
    'HD-14': 19440, 'HD-13': 21027, 'HD-12': 22032,
    'HD-09': 32076, 'HD-08': 32076
}

RS100_TARGET_MAP = {
    'HD-20': 23600, 'HD-16': 23000, 'HD-15': 23000,
    'HD-14': 30000, 'HD-13': 30000, 'HD-12': 33000,
    'HD-09': 45000, 'HD-08': 45000
}

CAPACITY_MAP = {
    'HD-20': 77040, 'HD-16': 76320, 'HD-15': 83520,
    'HD-14': 86400, 'HD-13': 84960, 'HD-12': 97920,
    'HD-09': 129600, 'HD-08': 129600
}


# Extra ranking factors for the heading machines (the weights can be edited in the Excel sheet).
HD_EXTRA_WEIGHTS = {"att": 15, "wt": 20, "roll": 10, "multi": 10, "dn": 10, "rs": 15, "util": 12, "size": 8}


def build_hd_extra(work, month_info):
    """Rs 100 bonus, machine utilisation and number of roller sizes per operator, per month and for all months."""
    w = work[work["Operator_Type"] == "Single"].copy()
    w = w[(w["_w"] != 0) | (w["_q"] != 0)]
    w["Month"] = w["Date"].map(month_of)
    w = w[w["Month"] != ""]
    qty = pd.to_numeric(w["Quantity"], errors="coerce").fillna(0)
    share = w["Operator_Count"].clip(lower=1)
    w["Rs100_Shifts"] = (qty > w["Machine"].map(RS100_TARGET_MAP)).astype(int)
    w["Rs100_Amount"] = w["Rs100_Shifts"] * 100 / share
    w["Util"] = qty / (w["Machine"].map(CAPACITY_MAP) / 2) * 100
    w["Size"] = w["RollerSize_Clean"].where(w["RollerSize_Clean"] != "(blank)")

    def summarise(g):
        return pd.Series({"Rs100_Shifts": int(g["Rs100_Shifts"].sum()), "Rs100_Amount": round(g["Rs100_Amount"].sum(), 2),
                          "Util_Sum": round(g["Util"].sum(), 2), "Util_Shifts": len(g), "Roller_Sizes": g["Size"].nunique()})

    per_month = w.groupby(["Month", "Operator_Clean"]).apply(summarise).reset_index()
    overall = w.groupby("Operator_Clean").apply(summarise).reset_index()
    overall.insert(0, "Month", ALL_MONTHS)
    out = pd.concat([overall, per_month], ignore_index=True).rename(columns={"Operator_Clean": "Operator"})
    for c in ("Rs100_Shifts", "Util_Shifts", "Roller_Sizes"):
        out[c] = out[c].astype(int)
    return out.sort_values(["Month", "Operator"], key=lambda c: c.str.lower()).reset_index(drop=True)


def process_excel(file, months=None):
    """months = optional list such as ['2026-10', '2026-11'] to report only those months."""
    # ==========================
    # EXTRACTION (finds every day-block, any column layout, skips Sundays)
    # ==========================
    df = extract_rows(file, HD_MACHINES, skip_sundays=SKIP_SUNDAYS, months=months)
    warnings = df.attrs.get("warnings", [])
    df['Quantity'] = pd.to_numeric(df['Quantity'], errors='coerce').fillna(0)

    # ==========================
    # OPERATOR NAMES (spelling clean-up)
    # ==========================
    analysis = analyse_operators(df, HD_MACHINES, aliases=HD_ALIASES)
    df['Operator_Clean'] = df['Operator'].map(lambda n: clean_name_for(analysis, n))
    analysis["extra"] = build_hd_extra(analysis["work"], analysis["month_info"])
    analysis["extra_weights"] = HD_EXTRA_WEIGHTS

    # ==========================
    # TARGETS
    # ==========================
    df['Target'] = df['Machine'].map(TARGET_MAP)
    df['Rs 100 Target'] = df['Machine'].map(RS100_TARGET_MAP)
    df['Rs 100 Bonus'] = np.where(df['Quantity'] > df['Rs 100 Target'], 100, 0)

    # ==========================
    # CAPACITY
    # ==========================
    df['Machine Capacity'] = df['Machine'].map(CAPACITY_MAP)
    df['Shift Capacity'] = df['Machine Capacity'] / 2

    # ==========================
    # UTILIZATION + RUNTIME
    # ==========================
    df['Utilization %'] = np.ceil((df['Quantity'] / df['Shift Capacity']) * 100)
    df['Runtime (mins)'] = np.ceil((df['Quantity'] / df['Shift Capacity']) * 720)

    detailed = df[['Sheet', 'Date', 'Machine', 'Shift', 'Operator', 'RollerSize', 'Weight', 'Quantity',
                   'Remarks', 'Target', 'Rs 100 Target', 'Rs 100 Bonus', 'Machine Capacity',
                   'Shift Capacity', 'Utilization %', 'Runtime (mins)', 'Operator_Clean', 'Operator_Count', 'Month']]

    # Machine / roller totals: when two operators shared one machine-shift the sheet row was copied
    # once per operator, so count each machine-shift only once here.
    per_machine = df.drop_duplicates(
        subset=['Sheet', 'Date', 'Machine', 'Shift', 'Row_Type', 'RollerSize', 'Weight', 'Quantity', 'Remarks'])

    # ==========================
    # MACHINE SUMMARY
    # ==========================
    machine_summary = per_machine.groupby('Machine').agg(
        Total_Quantity=('Quantity', 'sum'),
        Total_Target=('Target', 'sum'),
        Total_Rs100_Target=('Rs 100 Target', 'sum'),
        Total_Runtime=('Runtime (mins)', 'sum'),
        Total_Capacity=('Shift Capacity', 'sum'),
        Avg_Utilization=('Utilization %', 'mean')
    ).reset_index()

    machine_summary['Avg_Utilization'] = np.ceil(machine_summary['Avg_Utilization'])

    machine_summary['Idle_Time (mins)'] = (
        machine_summary['Total_Capacity'] / machine_summary['Total_Capacity'].iloc[0] * 720
    ) - machine_summary['Total_Runtime']

    # ==========================
    # ROLLER SUMMARY
    # ==========================
    roller_summary = per_machine.assign(
        RollerSize=per_machine['RollerSize'].replace('', '(blank)')
    ).groupby('RollerSize').agg(Total_Quantity=('Quantity', 'sum')).reset_index()

    # ==========================
    # ATTENDANCE (clean names, "NO NAME" is not a person)
    # ==========================
    work = analysis['work']
    attendance_df = work[['Date', 'Shift', 'Operator_Clean']].drop_duplicates().rename(
        columns={'Operator_Clean': 'Operator'})
    attendance_df['Month'] = attendance_df['Date'].map(month_of)

    # days present per operator, one column per month + total
    operator_attendance = (attendance_df.groupby(['Operator', 'Month'])['Date'].nunique()
                           .unstack('Month', fill_value=0))
    operator_attendance['Total'] = operator_attendance.sum(axis=1)
    operator_attendance = operator_attendance.reset_index()

    # people present per day/shift - a joint "A / B" entry counts as two people
    people = attendance_df.assign(Operator=attendance_df['Operator'].str.split(' / ')).explode('Operator')
    daily_attendance = people.drop_duplicates().groupby(['Date', 'Shift']).agg(
        Present=('Operator', 'nunique')
    ).reset_index()

    # ==========================
    # SAVE TO MEMORY
    # ==========================
    output = BytesIO()
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        detailed.to_excel(writer, sheet_name='Detailed_Data', index=False)
        machine_summary.to_excel(writer, sheet_name='Machine_Summary', index=False)
        roller_summary.to_excel(writer, sheet_name='Roller_Summary', index=False)
        operator_attendance.to_excel(writer, sheet_name='Operator_Attendance', index=False)
        daily_attendance.to_excel(writer, sheet_name='Daily_Attendance', index=False)

        # operator totals, date-wise view, drop-down lookup, ranking, one sheet per operator
        write_analysis_sheets(writer, df, analysis, HD_MACHINES)

    output.seek(0)
    output.warnings = warnings          # shown on the website (unreadable dates, duplicate dates)
    return output


if __name__ == "__main__":
    import sys

    if len(sys.argv) < 2:
        print("Usage: python excel_parser.py input.xlsx [output.xlsx]")
        raise SystemExit(1)

    src = sys.argv[1]
    dst = sys.argv[2] if len(sys.argv) > 2 else "processed_data.xlsx"
    with open(dst, "wb") as f:
        f.write(process_excel(src).getvalue())
    print(f"Saved {dst}")
