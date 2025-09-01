import pandas as pd
import numpy as np

# ==============================================================================
# --- CONFIGURATION: CHANGE THESE VALUES EACH MONTH ---
# ==============================================================================
TARGET_MONTH = 8
TECHNICIANS_LIST = [
    'ABDUR RASHID', 'AHMED ZAFAR', 'FARUK UL ISLAAM', 'Muzammil Faiz',
    'NASIR AHMED', 'Romeo Reantaso', 'Shaukat Mehmood', 'SYED AZAZ HAIDER',
    'ZEESHAN NAWAZ BATTH'
]

# ==============================================================================
# --- SCRIPT LOGIC: DO NOT CHANGE ANYTHING BELOW THIS LINE ---
# ==============================================================================

# --- 1. SETUP ---
HBB_INS_FILE = '1. HBB INS.csv'
WFBB_INS_FILE = '2. WFBB INS.csv'
HBB_FR_FILE = '3. HBB FR.xlsx'
WFBB_FR_FILE = '4. WFBB FR.xlsx'
HBB_FAULT_FILE = '5. HBB FAULT.csv'    # <-- NEW
WFBB_FAULT_FILE = '6. WFBB FAULT.csv' # <-- NEW
ITEM_ID_FILE = 'Item ID.xlsx'
INVENTORY_FILE = 'INVENTORY.xlsx'
month_map = {
    1: "January", 2: "February", 3: "March", 4: "April", 5: "May", 6: "June",
    7: "July", 8: "August", 9: "September", 10: "October", 11: "November", 12: "December"
}
month_name = month_map.get(TARGET_MONTH, f'Month_{TARGET_MONTH}')
OUTPUT_FILE = f'POS Check {month_name}.xlsx'

# <<< CHANGE: Added 'Error Code' to the final list of columns
FINAL_REPORT_COLUMNS = [
    'Sr. No.', 'NEW DEVICE ITEM CODE', 'NEW DEVICE SERIAL NUMBER', 'OLD ITEM ID',
    'OLD DEVICE ITEM CODE', 'OLD DEVICE SERIAL NUMBER', 'ORDER / TICKET NO',
    'FIXED LINE', 'DOC', 'INSTALLED BY', 'STATUS',
    '5 Speed Test Pic', '5 Speed Test Special Instructions', 'POS Status',
    'Type Of Installation', 'Faulty Replacement', 'CPE not supported high speed', 'Error Code'
]

print(f"--- Starting Report Generation for {month_name} (Fully Automatic Logic) ---")

# --- 2. LOAD ALL FILES ---
try:
    # <<< CHANGE: Added 'Status Reason' to ensure it's read as text
    dtype_map = {
        'Order ID/Ticket #': str, 'WO Number': str, 'New Device Item Code': str,
        'New Device Serial Number': str, 'Old Device Item Code': str,
        'Old Device Serial Number': str, 'OLD DEVICE ITEM CODE': str,
        'OLD ITEM ID': str, 'Order No': str, 'Item Code': str, 'Serial No': str,
        'Status Reason': str
    }
    hbb_ins_df = pd.read_csv(HBB_INS_FILE, dtype=dtype_map)
    hbb_ins_df['Type Of Installation'] = 'HBB INS'
    wfbb_ins_df = pd.read_csv(WFBB_INS_FILE, dtype=dtype_map)
    wfbb_ins_df['Type Of Installation'] = 'WFBB INS'
    all_ins_data = pd.concat([hbb_ins_df, wfbb_ins_df], ignore_index=True)
    
    hbb_fr_df = pd.read_excel(HBB_FR_FILE, dtype=dtype_map)
    hbb_fr_df['Type Of Installation'] = 'HBB FR'
    wfbb_fr_df = pd.read_excel(WFBB_FR_FILE, dtype=dtype_map)
    wfbb_fr_df['Type Of Installation'] = 'WFBB FR'
    all_fr_data = pd.concat([hbb_fr_df, wfbb_fr_df], ignore_index=True)
    
    # <-- NEW: Load the FAULT files -->
    hbb_fault_df = pd.read_csv(HBB_FAULT_FILE, dtype=dtype_map)
    wfbb_fault_df = pd.read_csv(WFBB_FAULT_FILE, dtype=dtype_map)
    all_fault_data = pd.concat([hbb_fault_df, wfbb_fault_df], ignore_index=True)

    item_id_lookup = pd.read_excel(ITEM_ID_FILE, dtype=dtype_map)
    inventory_data = pd.read_excel(INVENTORY_FILE, header=5, dtype=dtype_map)
    print("Successfully loaded all files.")
except Exception as e:
    print(f"An error occurred while loading files: {e}")
    exit()

# --- PART 1: PROCESS THE INS DATA ---
print("\n--- Processing INS Files ---")
ins_data_to_process = all_ins_data.copy()
ins_data_to_process['Closed Date & Time'] = pd.to_datetime(ins_data_to_process['Closed Date & Time'], errors='coerce', format='mixed')
is_closed_in_month_ins = (ins_data_to_process['Closed Date & Time'].dt.month == TARGET_MONTH)
ins_data_to_process['Technician'] = ins_data_to_process['Technician'].str.strip()
technician_matches_ins = ins_data_to_process['Technician'].isin(TECHNICIANS_LIST)
ins_data_filtered = ins_data_to_process.dropna(subset=['Closed Date & Time'])[technician_matches_ins & is_closed_in_month_ins]
ins_report = pd.merge(ins_data_filtered, inventory_data, left_on='Order ID/Ticket #', right_on='Order No', how='left')
ins_report['ORDER / TICKET NO'] = ins_report['Order ID/Ticket #']
ins_report['STATUS'] = ins_report['Job Status']
ins_report['DOC'] = ins_report['Closed Date & Time'].dt.strftime('%m/%d/%Y')
ins_report['INSTALLED BY'] = ins_report['Technician']
ins_report['FIXED LINE'] = ins_report['Phone Number']
ins_report['NEW DEVICE ITEM CODE'] = ins_report.get('Item Code')
ins_report['NEW DEVICE SERIAL NUMBER'] = ins_report.get('Serial No')


# --- PART 2: PROCESS THE FR DATA ---
print("\n--- Processing FR Files ---")
fr_data_to_process = all_fr_data.copy()
fr_data_to_process['Technician Name'] = fr_data_to_process['Technician Name'].str.strip()
technician_fr_data = fr_data_to_process[fr_data_to_process['Technician Name'].isin(TECHNICIANS_LIST)].copy()
technician_fr_data['Job Completed Date'] = pd.to_datetime(technician_fr_data['Job Completed Date'], format='%d-%b-%Y %I:%M %p', errors='coerce')
is_completed_in_month_fr = (technician_fr_data['Job Completed Date'].dt.month == TARGET_MONTH)
fr_data_filtered = technician_fr_data.dropna(subset=['Job Completed Date'])[is_completed_in_month_fr]
fr_report = pd.DataFrame()
fr_report['ORDER / TICKET NO'] = fr_data_filtered['WO Number']
fr_report['INSTALLED BY'] = fr_data_filtered['Technician Name']
fr_report['FIXED LINE'] = fr_data_filtered['Phone #']
fr_report['DOC'] = fr_data_filtered['Job Completed Date'].dt.strftime('%m/%d/%Y')
fr_report['NEW DEVICE ITEM CODE'] = fr_data_filtered['New Device Item Code']
fr_report['NEW DEVICE SERIAL NUMBER'] = fr_data_filtered['New Device Serial Number']
fr_report['OLD DEVICE ITEM CODE'] = fr_data_filtered['Old Device Item Code']
fr_report['OLD DEVICE SERIAL NUMBER'] = fr_data_filtered['Old Device Serial Number']
fr_report['Type Of Installation'] = fr_data_filtered['Type Of Installation']
fr_report = pd.merge(fr_report, item_id_lookup, on='OLD DEVICE ITEM CODE', how='left')


# --- NEW PART 3: PROCESS FAULT DATA TO CREATE A LOOKUP TABLE ---
print("\n--- Processing FAULT files to create an Error Code lookup ---")
fault_data_to_process = all_fault_data.copy()
fault_data_to_process['Closed Date & Time'] = pd.to_datetime(fault_data_to_process['Closed Date & Time'], errors='coerce', format='mixed')
is_closed_in_month_fault = (fault_data_to_process['Closed Date & Time'].dt.month == TARGET_MONTH)
fault_data_to_process['Technician'] = fault_data_to_process['Technician'].str.strip()
technician_matches_fault = fault_data_to_process['Technician'].isin(TECHNICIANS_LIST)
fault_data_filtered = fault_data_to_process.dropna(subset=['Closed Date & Time'])[is_closed_in_month_fault & technician_matches_fault]
# Create the lookup table from the filtered fault data
fault_lookup_df = fault_data_filtered[['Order ID/Ticket #', 'Status Reason']].copy()
fault_lookup_df.rename(columns={'Status Reason': 'Error Code'}, inplace=True)
fault_lookup_df.drop_duplicates(subset=['Order ID/Ticket #'], keep='first', inplace=True)
print(f"Found {len(fault_lookup_df)} unique tickets with Error Codes.")


# --- PART 4: COMBINE, MERGE, AND SORT ---
print("\n--- Combining data and merging Error Codes ---")
# First, combine the main reports
main_report_data = pd.concat([ins_report, fr_report], ignore_index=True)

# Now, merge the Error Code using the lookup table
final_report_data = pd.merge(
    main_report_data,
    fault_lookup_df,
    left_on='ORDER / TICKET NO',
    right_on='Order ID/Ticket #',
    how='left'
)
# Drop the extra key column from the merge
if 'Order ID/Ticket #' in final_report_data.columns:
    final_report_data = final_report_data.drop(columns=['Order ID/Ticket #'])

# Sort the entire report by date in ascending order
final_report_data['DOC_for_sorting'] = pd.to_datetime(final_report_data['DOC'], format='%m/%d/%Y', errors='coerce')
final_report_data.sort_values(by='DOC_for_sorting', ascending=True, inplace=True)
final_report_data.drop(columns=['DOC_for_sorting'], inplace=True)

# --- PART 5: FINALIZE AND EXPORT ---
if 'Sr. No' in final_report_data.columns:
    final_report_data = final_report_data.drop(columns=['Sr. No'])
if 'Sr. No.' in final_report_data.columns:
    final_report_data = final_report_data.drop(columns=['Sr. No.'])

final_report_data = final_report_data.reindex(columns=[col for col in FINAL_REPORT_COLUMNS if col != 'Sr. No.'])
final_report_data.insert(0, 'Sr. No.', range(1, len(final_report_data) + 1))

final_report_data.to_excel(OUTPUT_FILE, index=False)
print(f"\n--- SUCCESS! ---")
print(f"Report '{OUTPUT_FILE}' has been generated with a total of {len(final_report_data)} rows.")