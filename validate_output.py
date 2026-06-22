import pandas as pd
import numpy as np
import openpyxl
import os

file_path = r"c:\Users\ppc.controllers\Desktop\pen\C&B PENDING REPORT 12.06.2026.xlsx"

if not os.path.exists(file_path):
    print("Excel file not found!")
    exit(1)

# 1. Read Excel file sheets
print("Reading sheets...")
df_cb = pd.read_excel(file_path, sheet_name='CB PENDING')
df_cot1 = pd.read_excel(file_path, sheet_name='COT 1')
df_cot2 = pd.read_excel(file_path, sheet_name='COT 2')
df_cot3 = pd.read_excel(file_path, sheet_name=' COT 3')

# 2. Clean JobCardNum
def clean_jobcard(df):
    df = df.copy()
    if 'JobCardNum' in df.columns:
        df['JobCardNum_Clean'] = df['JobCardNum'].astype(str).str.replace('M-', '', case=False).str.strip()
        df['JobCardNum_Clean'] = pd.to_numeric(df['JobCardNum_Clean'], errors='coerce')
    return df

df_cb = clean_jobcard(df_cb)
df_cot1 = clean_jobcard(df_cot1)
df_cot2 = clean_jobcard(df_cot2)
df_cot3 = clean_jobcard(df_cot3)

# 3. Process CB PENDING -1 (Custom value)
cb_merged = df_cb[['JobCardNum_Clean', 'TeethCount', 'LastScanningLocation']].copy()
cb_merged = cb_merged.dropna(subset=['LastScanningLocation'])
cb_merged = cb_merged[cb_merged['LastScanningLocation'].str.strip() != '']

cot1_sub = df_cot1[['JobCardNum_Clean', 'model to opaque cutt of deviated']].rename(columns={'model to opaque cutt of deviated': 'COT_1'}).drop_duplicates(subset=['JobCardNum_Clean'])
cb_merged = cb_merged.merge(cot1_sub, on='JobCardNum_Clean', how='left')

cot2_sub = df_cot2[['JobCardNum_Clean', 'model to opaque cutt of deviated']].rename(columns={'model to opaque cutt of deviated': 'COT_2'}).drop_duplicates(subset=['JobCardNum_Clean'])
cb_merged = cb_merged.merge(cot2_sub, on='JobCardNum_Clean', how='left')

cot3_sub = df_cot3[['JobCardNum_Clean', 'model to opaque cutt of deviated']].rename(columns={'model to opaque cutt of deviated': 'COT_3'}).drop_duplicates(subset=['JobCardNum_Clean'])
cb_merged = cb_merged.merge(cot3_sub, on='JobCardNum_Clean', how='left')

def compute_custom(row):
    vals = [str(row['COT_1']).upper(), str(row['COT_2']).upper(), str(row['COT_3']).upper()]
    count_yes = sum(1 for v in vals if v == 'YES')
    if count_yes == 1:
        return 'Yes'
    elif count_yes > 1:
        return 1
    else:
        return 0

cb_merged['Custom'] = cb_merged.apply(compute_custom, axis=1)

# 4. Calculate core metrics
total_pending = cb_merged['TeethCount'].sum()

# Despatch Section has "BILL", "LOGISTICS", "PACKING" in location
is_despatch = cb_merged['LastScanningLocation'].astype(str).str.contains('BILL|LOGISTICS|PACKING', case=False, na=False)
despatch_pending = cb_merged[is_despatch]['TeethCount'].sum()
floor_pending = total_pending - despatch_pending

model_opaque_deviated = cb_merged[cb_merged['Custom'] != 0]['TeethCount'].sum()

# 5. Process Shifts (COT 3 (2))
# Target report date is 2026-06-12
today = pd.Timestamp(2026, 6, 12)
yesterday = today - pd.Timedelta(days=1)

a_start = pd.Timestamp(today.year, today.month, today.day, 6, 0, 0)
a_end = pd.Timestamp(today.year, today.month, today.day, 9, 0, 0)
c_start = pd.Timestamp(yesterday.year, yesterday.month, yesterday.day, 23, 0, 0)
c_end = pd.Timestamp(today.year, today.month, today.day, 6, 0, 0)

cb_pending_3_jobcards = set(df_cb['JobCardNum_Clean'].dropna())
cot3_filtered = df_cot3[df_cot3['JobCardNum_Clean'].isin(cb_pending_3_jobcards)].copy()

cb_custom_map = cb_merged.set_index('JobCardNum_Clean')['Custom'].to_dict()
cot3_filtered['CB_PENDING_Custom'] = cot3_filtered['JobCardNum_Clean'].map(cb_custom_map)
cot3_filtered = cot3_filtered[cot3_filtered['CB_PENDING_Custom'] == 0]

cot3_filtered['ActualDispatchDateTime_parsed'] = pd.to_datetime(cot3_filtered['ActualDispatchDateTime'], errors='coerce')

def get_shift(dt):
    if pd.isna(dt):
        return None
    if dt >= a_start and dt < a_end:
        return 'A SHIFT'
    elif dt >= c_start and dt < c_end:
        return 'C SHIFT'
    else:
        return 'B SHIFT'

shifts = cot3_filtered['ActualDispatchDateTime_parsed'].apply(get_shift)
counts = cot3_filtered.groupby(shifts)['TeethCount'].sum().to_dict()

shift_a_count = counts.get('A SHIFT', 0)
shift_b_count = counts.get('B SHIFT', 0)
shift_c_count = counts.get('C SHIFT', 0)

# 6. Read workbook to compare actual report values
wb = openpyxl.load_workbook(file_path, data_only=True)
sheet = wb['REPORT']

actual_floor = sheet['B62'].value
actual_despatch = sheet['B63'].value
actual_total = sheet['B64'].value
actual_model_opaque = sheet['B65'].value
actual_shift_b = sheet['B66'].value
actual_shift_c = sheet['B67'].value
actual_shift_a = sheet['B68'].value

print("\n--- COMPARISON RESULTS ---")
print(f"Total Pending: Calculated={total_pending}, Excel={actual_total} -> {'PASS' if total_pending == actual_total else 'FAIL'}")
print(f"Floor Pending: Calculated={floor_pending}, Excel={actual_floor} -> {'PASS' if floor_pending == actual_floor else 'FAIL'}")
print(f"Despatch Pending: Calculated={despatch_pending}, Excel={actual_despatch} -> {'PASS' if despatch_pending == actual_despatch else 'FAIL'}")
print(f"Model to Opaque Deviated: Calculated={model_opaque_deviated}, Excel={actual_model_opaque} -> {'PASS' if model_opaque_deviated == actual_model_opaque else 'FAIL'}")
print(f"Shift A (Amal): Calculated={shift_a_count}, Excel={actual_shift_a} -> {'PASS' if shift_a_count == actual_shift_a else 'FAIL'}")
print(f"Shift B (Other): Calculated={shift_b_count}, Excel={actual_shift_b} -> {'PASS' if shift_b_count == actual_shift_b else 'FAIL'}")
print(f"Shift C (Baiju): Calculated={shift_c_count}, Excel={actual_shift_c} -> {'PASS' if shift_c_count == actual_shift_c else 'FAIL'}")

all_pass = (
    total_pending == actual_total and
    floor_pending == actual_floor and
    despatch_pending == actual_despatch and
    model_opaque_deviated == actual_model_opaque and
    shift_a_count == actual_shift_a and
    shift_b_count == actual_shift_b and
    shift_c_count == actual_shift_c
)

if all_pass:
    print("\nSUCCESS: All calculations matched perfectly!")
    exit(0)
else:
    print("\nFAILURE: Some calculations did not match.")
    exit(1)
