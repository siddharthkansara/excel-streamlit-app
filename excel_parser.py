import numpy as np
import pandas as pd
import openpyxl
from datetime import datetime
from io import BytesIO

def split_operators(op_value):
    if op_value is None:
        return ["NO NAME"]
    return [o.strip() for o in str(op_value).replace("+", ",").split(",") if o.strip()]

def is_date_cell(value):
    return isinstance(value, datetime) or (
        isinstance(value, str) and value.strip().upper().startswith("DATE")
    )

def extract_date(value):
    try:
        if isinstance(value, datetime):
            return value.date()
        return datetime.strptime(value.split(":")[-1].strip(), "%d.%m.%Y").date()
    except:
        return None

def process_excel(file):

    all_data = []
    wb = openpyxl.load_workbook(file, data_only=True)

    # ==========================
    # EXTRACTION (DYNAMIC)
    # ==========================
    for sheet_name in wb.sheetnames:
        sheet = wb[sheet_name]

        if sheet.max_row < 10:
            continue

        block_starts = [
            row for row in range(1, sheet.max_row + 1)
            if is_date_cell(sheet.cell(row=row, column=21).value)
        ]

        for block_start in block_starts:
            block_date = extract_date(sheet.cell(row=block_start, column=21).value)
            current_row = block_start + 6

            while True:
                if current_row > sheet.max_row:
                    break

                machine = sheet.cell(row=current_row, column=2).value
                if not machine:
                    break

                try:
                    operator_d = sheet.cell(row=current_row, column=3).value
                    roller_d = sheet.cell(row=current_row, column=5).value
                    weight_d = sheet.cell(row=current_row, column=6).value
                    quantity_d = sheet.cell(row=current_row, column=7).value
                    remarks_d = sheet.cell(row=current_row, column=9).value

                    operator_n = sheet.cell(row=current_row, column=11).value
                    roller_n = sheet.cell(row=current_row, column=15).value
                    weight_n = sheet.cell(row=current_row, column=16).value
                    quantity_n = sheet.cell(row=current_row, column=17).value
                    remarks_n = sheet.cell(row=current_row, column=18).value

                    machine = str(machine).strip().upper()

                    for op in split_operators(operator_d):
                        all_data.append({
                            'Sheet': sheet_name,
                            'Date': block_date,
                            'Machine': machine,
                            'Shift': 'Day',
                            'Operator': op,
                            'RollerSize': str(roller_d),
                            'Weight': weight_d,
                            'Quantity': quantity_d,
                            'Remarks': remarks_d
                        })

                    for op in split_operators(operator_n):
                        all_data.append({
                            'Sheet': sheet_name,
                            'Date': block_date,
                            'Machine': machine,
                            'Shift': 'Night',
                            'Operator': op,
                            'RollerSize': str(roller_n),
                            'Weight': weight_n,
                            'Quantity': quantity_n,
                            'Remarks': remarks_n
                        })

                except:
                    pass

                current_row += 1

    if not all_data:
        raise ValueError("No data extracted")

    df = pd.DataFrame(all_data)

    # ==========================
    # CLEAN
    # ==========================
    df['Date'] = pd.to_datetime(df['Date'], errors='coerce').dt.date
    df['Quantity'] = pd.to_numeric(df['Quantity'], errors='coerce').fillna(0)

    # ==========================
    # TARGETS
    # ==========================
    target_map = {
        'HD-20': 15600, 'HD-16': 17499,'HD-16 B': 17499,
        'HD-14': 19440, 'HD-13': 21027, 'HD-12': 22032,
        'HD-09': 32076, 'HD-08': 32076
    }

    rs100_target_map = {
        'HD-20': 23600, 'HD-16': 23000,'HD-16 B': 23000,
        'HD-14': 30000, 'HD-13': 30000, 'HD-12': 33000,
        'HD-09': 45000, 'HD-08': 45000
    }

    df['Target'] = df['Machine'].map(target_map)
    df['Rs 100 Target'] = df['Machine'].map(rs100_target_map)

    df['Rs 100 Bonus'] = np.where(
        df['Quantity'] > df['Rs 100 Target'], 100, 0
    )

    # ==========================
    # CAPACITY
    # ==========================
    capacity_map = {
        'HD-20': 77040, 'HD-16': 76320, 'HD-16 B': 83520,
        'HD-14': 86400, 'HD-13': 84960, 'HD-12': 97920,
        'HD-09': 129600, 'HD-08': 129600
    }

    df['Machine Capacity'] = df['Machine'].map(capacity_map)
    df['Shift Capacity'] = df['Machine Capacity'] / 2

    # ==========================
    # UTILIZATION + RUNTIME
    # ==========================
    df['Utilization %'] = np.ceil(
        (df['Quantity'] / df['Shift Capacity']) * 100
    )

    df['Runtime (mins)'] = np.ceil(
        (df['Quantity'] / df['Shift Capacity']) * 720
    )

    # ==========================
    # MACHINE SUMMARY
    # ==========================
    machine_summary = df.groupby('Machine').agg(
        Total_Quantity=('Quantity','sum'),
        Total_Target=('Target','sum'),
        Total_Rs100_Target=('Rs 100 Target','sum'),
        Total_Runtime=('Runtime (mins)','sum'),
        Total_Capacity=('Shift Capacity','sum'),
        Avg_Utilization=('Utilization %','mean')
    ).reset_index()

    machine_summary['Avg_Utilization'] = np.ceil(machine_summary['Avg_Utilization'])

    machine_summary['Idle_Time (mins)'] = (
        machine_summary['Total_Capacity'] / machine_summary['Total_Capacity'].iloc[0] * 720
    ) - machine_summary['Total_Runtime']

    # ==========================
    # ROLLER SUMMARY
    # ==========================
    roller_summary = df.groupby('RollerSize').agg(
        Total_Quantity=('Quantity','sum')
    ).reset_index()

    # ==========================
    # ATTENDANCE
    # ==========================
    attendance_df = df[['Date','Shift','Operator']].drop_duplicates()

    operator_attendance = attendance_df.groupby('Operator').agg(
        Days_Present=('Date','nunique')
    ).reset_index()

    daily_attendance = attendance_df.groupby(['Date','Shift']).agg(
        Present=('Operator','nunique')
    ).reset_index()

    # ==========================
    # SAVE TO MEMORY
    # ==========================
    output = BytesIO()
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        df.to_excel(writer, sheet_name='Detailed_Data', index=False)
        machine_summary.to_excel(writer, sheet_name='Machine_Summary', index=False)
        roller_summary.to_excel(writer, sheet_name='Roller_Summary', index=False)
        operator_attendance.to_excel(writer, sheet_name='Operator_Attendance', index=False)
        daily_attendance.to_excel(writer, sheet_name='Daily_Attendance', index=False)

    output.seek(0)
    return output
