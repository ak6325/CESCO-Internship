import pandas as pd
import numpy as np

# --- 1. SETUP: Define filenames and filter criteria ---

# Source Filenames
HBB_INS_FILE = '1. HBB INS.csv'
WFBB_INS_FILE = '2. WFBB INS.csv'
HBB_FR_FILE = '3. HBB FR.xlsx'
WFBB_FR_FILE = '4. WFBB FR.xlsx'
ITEM_ID_FILE = 'Item ID.xlsx'
INVENTORY_FILE = 'INVENTORY.xlsx'

# Report Filename
OUTPUT_FILE = 'Technician_Report_July_try.xlsx'

# Filter Criteria
TARGET_MONTH = 7  # 7 = July
TECHNICIANS_LIST = [
    'ABDUR RASHID', 'AHMED ZAFAR', 'FARUK UL ISLAAM', 'Muzammil Faiz',
    'NASIR AHMED', 'Romeo Reantaso', 'Shaukat Mehmood', 'SYED AZAZ HAIDER',
    'ZEESHAN NAWAZ BATTH'
]

# Final report column structure
FINAL_REPORT_COLUMNS = [
    'Sr. No.', 'NEW DEVICE ITEM CODE', 'NEW DEVICE SERIAL NUMBER', 'OLD ITEM ID',
    'OLD DEVICE ITEM CODE', 'OLD DEVICE SERIAL NUMBER', 'ORDER / TICKET NO',
    'FIXED LINE', 'DOC', 'INSTALLED BY', 'STATUS',
    '5 Speed Test Pic', '5 Speed Test Special Instructions', 'POS Status',
    'Type Of Installation', 'x', 'CPE not supported high speed'
]

print("--- Starting Report Generation (With INVENTORY Merge) ---")

# --- 2. LOAD ALL FILES ---
try:
    hbb_ins = pd.read_csv(HBB_INS_FILE)
    wfbb_ins = pd.read_csv(WFBB_INS_FILE)
    all_ins_data = pd.concat([hbb_ins, wfbb_ins], ignore_index=True)
    print("Successfully loaded and combined INS files.")

    hbb_fr = pd.read_excel(HBB_FR_FILE)
    wfbb_fr = pd.read_excel(WFBB_FR_FILE)
    all_fr_data = pd.concat([hbb_fr, wfbb_fr], ignore_index=True)
    print("Successfully loaded and combined FR files.")

    item_id_lookup = pd.read_excel(ITEM_ID_FILE)
    item_id_lookup['OLD DEVICE ITEM CODE'] = item_id_lookup['OLD DEVICE ITEM CODE'].astype(str).str.strip()
    print(f"Successfully loaded '{ITEM_ID_FILE}'.")
    
    # <<< THIS IS THE FINAL, CORRECTED LINE FOR READING THE INVENTORY FILE >>>
    # We tell pandas to use the SIXTH row (index 5) as the header row.
    inventory_data = pd.read_excel(INVENTORY_FILE, header=5)
    print(f"Successfully loaded '{INVENTORY_FILE}' (skipping all title rows).")

except FileNotFoundError as e:
    print(f"\nERROR: File not found -> {e}")
    exit()
except Exception as e:
    print(f"An error occurred while reading the files: {e}")
    exit()

# --- PART 1: PROCESS THE INS DATA ---
print("\n--- Processing INS Files ---")
ins_data_filtered = all_ins_data.copy()
ins_data_filtered['Scheduled Dt & Time'] = pd.to_datetime(ins_data_filtered['Scheduled Dt & Time'], errors='coerce')
ins_data_filtered = ins_data_filtered[
    (ins_data_filtered['Scheduled Dt & Time'].dt.month == TARGET_MONTH) &
    (ins_data_filtered['Technician'].isin(TECHNICIANS_LIST))
]
print(f"Found {len(ins_data_filtered)} initial records in INS files matching criteria.")

# Standardize keys for merging
ins_data_filtered['Order ID/Ticket #'] = ins_data_filtered['Order ID/Ticket #'].astype(str).str.strip()
inventory_data['Order No'] = inventory_data['Order No'].astype(str).str.strip()

# Perform the merge using the correct keys
ins_report = pd.merge(
    left=ins_data_filtered,
    right=inventory_data,
    left_on='Order ID/Ticket #',
    right_on='Order No',
    how='left'
)
print(f"After merging with INVENTORY, there are now {len(ins_report)} rows for the INS report.")

# Populate the report columns from the merged data
ins_report['ORDER / TICKET NO'] = ins_report['Order ID/Ticket #']
ins_report['STATUS'] = ins_report['Job Status']
ins_report['DOC'] = ins_report['Scheduled Dt & Time'].dt.strftime('%Y-%m-%d')
ins_report['INSTALLED BY'] = ins_report['Technician']
ins_report['FIXED LINE'] = ins_report['Phone Number']

# <<< BUG FIX: Map the columns from INVENTORY to the final report columns >>>
# The inventory file does not have OLD device info, so those are not mapped here.
ins_report['NEW DEVICE ITEM CODE'] = ins_report['Item Code']
ins_report['NEW DEVICE SERIAL NUMBER'] = ins_report['Serial No']


# --- PART 2: PROCESS THE FR DATA ---
print("\n--- Processing FR Files ---")
fr_data_filtered = all_fr_data.copy()
fr_data_filtered['Job Created Date'] = pd.to_datetime(fr_data_filtered['Job Created Date'], errors='coerce')
fr_data_filtered = fr_data_filtered[
    (fr_data_filtered['Job Created Date'].dt.month == TARGET_MONTH) &
    (fr_data_filtered['Technician Name'].isin(TECHNICIANS_LIST))
]
print(f"Found {len(fr_data_filtered)} records in FR files matching criteria.")

fr_report = pd.DataFrame()
fr_report['ORDER / TICKET NO'] = fr_data_filtered['WO Number']
fr_report['INSTALLED BY'] = fr_data_filtered['Technician Name']
fr_report['FIXED LINE'] = fr_data_filtered['Phone #']
fr_report['DOC'] = fr_data_filtered['Job Created Date'].dt.strftime('%Y-%m-%d')
fr_report['NEW DEVICE ITEM CODE'] = fr_data_filtered['New Device Item Code']
fr_report['NEW DEVICE SERIAL NUMBER'] = fr_data_filtered['New Device Serial Number']
fr_report['OLD DEVICE ITEM CODE'] = fr_data_filtered['Old Device Item Code']
fr_report['OLD DEVICE SERIAL NUMBER'] = fr_data_filtered['Old Device Serial Number']

fr_report['OLD DEVICE ITEM CODE'] = fr_report['OLD DEVICE ITEM CODE'].astype(str).str.strip()
fr_report = pd.merge(fr_report, item_id_lookup, left_on='OLD DEVICE ITEM CODE', right_on='OLD DEVICE ITEM CODE', how='left')


# --- PART 3: COMBINE THE TWO DATASETS ---
print("\n--- Combining INS and FR data ---")
final_report_data = pd.concat([ins_report, fr_report], ignore_index=True)

final_report_data = final_report_data.reindex(columns=[col for col in FINAL_REPORT_COLUMNS if col != 'Sr. No.'])
final_report_data.insert(0, 'Sr. No.', range(1, len(final_report_data) + 1))

# --- PART 4: EXPORT THE FINAL REPORT ---
final_report_data.to_excel(OUTPUT_FILE, index=False)

print(f"\n--- SUCCESS! ---")
print(f"Report '{OUTPUT_FILE}' has been generated with a total of {len(final_report_data)} rows.")