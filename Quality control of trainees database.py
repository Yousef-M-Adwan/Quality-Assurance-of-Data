import pandas as pd
import os
from openpyxl.styles import PatternFill

# --- 1. DEFINE FILE PATHS ---
input_file_path = r'C:\Yousef\Sawasya III\Data of Results\Data of Beneficiaries\Combined data of Trainees.xlsx'
output_file_path = r'C:\Yousef\Sawasya III\Data Analysis and visualizations\Quality Control of Beneficiaries data\QC_Report_Trainees.xlsx'

# --- 2. DEFINE VALID CODES AND MAPS ---
valid_codes = {
    'Sex': {1: 'Male', 2: 'Female'},
    'Governorate': {
        1: 'Jenin', 2: 'Tubas', 3: 'Tulkarem', 4: 'Nablus', 5: 'Qalqilia', 6: 'Salfit',
        7: 'Ramallah and Al-Bireh', 8: 'Jericho and Al-Aghwar', 9: 'Jerusalem J1', 10: 'Jerusalem J2',
        11: 'Bethlehem', 12: 'Hebron', 13: 'North Gaza', 14: 'Gaza', 15: 'Dier Al-Balah',
        16: 'Khan Younis', 17: 'Rafah'
    },
    'Area_Classification': {
        1: 'East Jerusalem', 2: 'Area A&B', 3: 'Area C', 4: 'Hebron H2', 5: 'Gaza Strip'
    },
    'Type_Locality': {1: 'Urban', 2: 'Rural', 3: 'Camp', 4: 'Bedouin'},
    'Marital_Status': {
        1: 'Never Married (Single)', 2: 'Married', 3: 'Divorced', 4: 'Widowed', 5: 'Separated'
    },
    'Disability': {
        1: 'No disability', 2: 'Physical disability', 3: 'Hearing impairment',
        4: 'Visual impairment', 5: 'Other type of disability'
    },
    'Type_Work': {
        1: 'Student', 2: 'Lawyer', 3: 'Judge', 4: 'Psychologist', 5: 'Administrative',
        6: 'Prosecutor', 7: 'Judicial Officer', 8: 'Legal Advisor', 9: 'Other'
    },
    'Institution_type': {
        1: 'Governmental', 2: 'Non Governmental', 3: 'Independent private business',
        4: 'International organization', 5: 'Other, specify', 6: 'Not Applicable'
    },
    'Social_Justice': {1: 'Yes', 2: 'No'}
}


# --- 3. HELPER FUNCTIONS ---
def highlight_errors(row, error_log_map):
    """Applies red background to cells with errors."""
    styles = [''] * len(row)
    if row.name in error_log_map:
        errors_for_this_row = error_log_map[row.name]
        for err in errors_for_this_row:
            try:
                col_name = err['col']
                if col_name in row.index:
                    col_index = row.index.get_loc(col_name)
                    styles[col_index] = 'background-color: #FFC7CE; color: #9C0006'
            except KeyError:
                pass
    return styles


# --- 4. MAIN SCRIPT ---
try:
    print("--- Starting Trainees Data Quality Check ---")

    if not os.path.exists(input_file_path):
        print(f"ERROR: Input file not found at: {input_file_path}")
        exit()

    print(f"Loading data from: {input_file_path}")
    # Load with header=0 (English row)
    df_raw = pd.read_excel(input_file_path, header=0)

    # --- CLEANING STEPS ---
    # 1. Remove "Unnamed" columns
    df_raw.columns = df_raw.columns.astype(str)
    df_raw = df_raw.loc[:, ~df_raw.columns.str.contains('^Unnamed')]

    # 2. Remove Arabic Header Row
    # Check if the first row's 'Sex' column is NOT a number (e.g., 'الجنس')
    if len(df_raw) > 0:
        first_sex_val = str(df_raw.iloc[0].get('Sex', ''))
        # If it's not '1' or '2', assume it's the Arabic header
        if first_sex_val not in ['1', '2', '1.0', '2.0']:
            print("Dropping Arabic header row...")
            df_raw = df_raw.iloc[1:].copy()

    # 3. Clean Empty Rows
    # Drop rows where ALL columns are empty
    df_raw.dropna(how='all', inplace=True)

    # Drop rows where 'Name' or 'Sex' is missing (mandatory fields) to filter out formatting rows
    if 'Name' in df_raw.columns:
        df_raw = df_raw.dropna(subset=['Name'])

    df_raw.reset_index(drop=True, inplace=True)
    print(f"Data cleaned. Found {len(df_raw)} records to check.")

    # --- LOGIC SETS ---
    error_rows = []
    error_log = {}

    wb_govs = list(range(1, 13))
    gaza_govs = list(range(13, 18))
    wb_areas = [1, 2, 3, 4]
    gaza_areas = [5]

    # --- CHECKS ---
    print("Running quality checks...")
    for index, row in df_raw.iterrows():
        current_errors = []

        # 1. Check Valid Codes
        for col, valid_map in valid_codes.items():
            if col in row:
                val = row[col]
                if pd.isna(val) or val == '':
                    continue
                try:
                    num_val = float(val)
                    if num_val not in valid_map:
                        current_errors.append({'col': col, 'msg': f'Invalid Code: {val}'})
                except (ValueError, TypeError):
                    current_errors.append({'col': col, 'msg': f'Non-numeric: {val}'})

        # 2. Check Displaced
        if 'Displaced' in row:
            val = row['Displaced']
            if pd.notna(val):
                try:
                    if float(val) < 0:
                        current_errors.append({'col': 'Displaced', 'msg': 'Negative value'})
                except:
                    current_errors.append({'col': 'Displaced', 'msg': 'Must be a number'})

        # 3. Logical: Gov vs Area
        gov = row.get('Governorate')
        area = row.get('Area_Classification')
        if pd.notna(gov) and pd.notna(area):
            try:
                gov = float(gov)
                area = float(area)
                if gov in wb_govs and area not in wb_areas:
                    current_errors.append({'col': 'Area_Classification', 'msg': 'Gov is WB, Area is not WB'})
                elif gov in gaza_govs and area not in gaza_areas:
                    current_errors.append({'col': 'Area_Classification', 'msg': 'Gov is Gaza, Area is not Gaza'})
            except:
                pass

                # 4. Logical: Student vs Institution Type
        # If Type_Work is 1 (Student), Institution_type must be 6 (Not Applicable)
        type_work = row.get('Type_Work')
        inst_type = row.get('Institution_type')

        if pd.notna(type_work):
            try:
                if float(type_work) == 1:  # Student
                    if pd.notna(inst_type):
                        if float(inst_type) != 6:
                            current_errors.append(
                                {'col': 'Institution_type', 'msg': 'Students must have Institution Type 6 (N/A)'})
                    else:
                        # If it's blank, we might want to flag it or assume it's okay.
                        # Let's flag it as "Missing (should be 6)" if strict.
                        pass
            except:
                pass

        if current_errors:
            error_rows.append(index)
            error_log[index] = current_errors

    # --- OUTPUT ---
    if not error_rows:
        print(f"Great! No data quality issues found in {len(df_raw)} records.")
    else:
        print(f"Found {len(set(error_rows))} rows with issues.")

        # Label the data for the report
        df_labeled = df_raw.copy()
        for col, mapping in valid_codes.items():
            if col in df_labeled.columns:
                original = df_labeled[col].copy()
                numeric = pd.to_numeric(original, errors='coerce')
                df_labeled[col] = numeric.map(mapping).fillna(original)

        # Filter to error rows
        df_report = df_labeled.loc[sorted(list(set(error_rows)))].copy()


        def get_msg(idx):
            return "; ".join([f"[{e['col']}: {e['msg']}]" for e in error_log.get(idx, [])])


        df_report['Error_Description'] = df_report.index.map(get_msg)

        # Save
        print("Saving report...")
        styler = df_report.style.apply(highlight_errors, axis=1, error_log_map=error_log)

        if not os.path.exists(os.path.dirname(output_file_path)):
            os.makedirs(os.path.dirname(output_file_path))

        with pd.ExcelWriter(output_file_path, engine='openpyxl') as writer:
            styler.to_excel(writer, sheet_name='QC_Errors', index=False)

            # Formatting
            ws = writer.book['QC_Errors']
            ws.freeze_panes = 'A2'
            for col in ws.columns:
                max_len = 0
                try:
                    if col[0].value: max_len = len(str(col[0].value))
                    for cell in col[1:20]:
                        if cell.value: max_len = max(max_len, len(str(cell.value)))
                except:
                    pass
                ws.column_dimensions[col[0].column_letter].width = min(max_len + 2, 60)

        print(f"Report saved: {output_file_path}")

except Exception as e:
    print(f"Critical Error: {e}")