import pandas as pd
import os
from openpyxl.styles import PatternFill

# --- 1. DEFINE FILE PATHS ---
input_file_path = r'C:\Yousef\Sawasya III\Data of Results\Data of Beneficiaries\Compiled database of Consultations, Mediations, arbitration, and Psychosocial support.xlsx'
output_file_path = r'C:\Yousef\Sawasya III\Data Analysis and visualizations\Quality Control of Beneficiaries data\QC_Report_Services_Support.xlsx'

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
    'Disability_Type': {
        1: 'No disability', 2: 'Physical disability', 3: 'Hearing impairment',
        4: 'Visual impairment', 5: 'Other type of disability'
    },
    'Type_Service': {
        1: 'Legal consultation', 2: 'Psychosocial support', 3: 'Mediation', 4: 'Arbitration'
    },
    'Address_Service': {
        1: 'Premises of service provider', 2: 'Mobile services', 3: 'Online service'
    },
    'Jurisdiction': {1: 'Palestinian', 2: 'Israeli'},
    'Case_Status': {
        1: 'Case Resolved', 2: 'Pending/Ongoing', 3: 'Case Referred to Court',
        4: 'Agreement Pending Finalization', 5: 'Mediation/Arbitration Terminated', 99: 'Not Applicable'
    },
    'Case_Type': {i: 'Type' for i in range(1, 28)}
}
valid_codes['Case_Type'][99] = 'Not Applicable'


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
    print("--- Starting Data Quality Check ---")

    if not os.path.exists(input_file_path):
        print(f"ERROR: Input file not found at: {input_file_path}")
        exit()

    print(f"Loading data from: {input_file_path}")
    # Load data using header=1 (the English row)
    df_raw = pd.read_excel(input_file_path, header=1)

    # --- FIX 1: Remove "Unnamed" columns ---
    # Convert headers to string first to avoid errors
    df_raw.columns = df_raw.columns.astype(str)
    df_raw = df_raw.loc[:, ~df_raw.columns.str.contains('^Unnamed')]

    # --- FIX 2: Remove the Arabic header row ---
    # The row immediately following the header is usually the Arabic translation.
    # We check if the first row's 'Sex' column contains Arabic text or isn't a number
    if len(df_raw) > 0:
        first_val = str(df_raw.iloc[0].get('Sex', ''))
        # If 'Sex' is not 1 or 2 (it's likely 'الجنس'), drop the row
        if first_val not in ['1', '2', '1.0', '2.0']:
            print("Dropping Arabic header row...")
            df_raw = df_raw.iloc[1:].copy()

    # --- FIX 3: Clean Empty Rows ---
    # Drop rows where ALL columns are empty
    df_raw.dropna(how='all', inplace=True)

    # Drop rows where mandatory columns (like Type_Service) are missing
    if 'Type_Service' in df_raw.columns:
        df_raw = df_raw.dropna(subset=['Type_Service'])

    # Reset index after dropping rows
    df_raw.reset_index(drop=True, inplace=True)

    print(f"Data cleaned. Found {len(df_raw)} actual records to check.")

    # --- C. Initialize Error Logging ---
    error_rows = []
    error_log = {}

    wb_govs = list(range(1, 13))
    gaza_govs = list(range(13, 18))
    wb_areas = [1, 2, 3, 4]
    gaza_areas = [5]

    # --- D. Run Checks ---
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

        # 2. Check Displacements_Number & Age
        if 'Displacements_Number' in row:
            val = row['Displacements_Number']
            if pd.notna(val):
                try:
                    if float(val) < 0:
                        current_errors.append({'col': 'Displacements_Number', 'msg': 'Negative value'})
                except:
                    current_errors.append({'col': 'Displacements_Number', 'msg': 'Must be a number'})

        if 'Age' in row:
            val = row['Age']
            if pd.notna(val):
                try:
                    float(val)
                except:
                    current_errors.append({'col': 'Age', 'msg': 'Must be a number'})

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

        # 4. Logical: Service Type Rules
        svc_type = row.get('Type_Service')
        case_status = row.get('Case_Status')
        case_type = row.get('Case_Type')

        if pd.notna(svc_type):
            try:
                svc_type = float(svc_type)

                # PSS (2) AND Arbitration (4) -> Case Type = 99
                if svc_type in [2, 4]:
                    if pd.notna(case_type) and float(case_type) != 99:
                        current_errors.append({'col': 'Case_Type', 'msg': f'Service Type {int(svc_type)} requires Case Type 99'})

                # Consultation (1), PSS (2), and Arbitration (4) -> Case Status = 99
                if svc_type in [1, 2, 4]:
                    if pd.notna(case_status) and float(case_status) != 99:
                        current_errors.append({'col': 'Case_Status', 'msg': f'Service Type {int(svc_type)} requires Case Status 99'})

                # Mediation (3) -> Case Status required (1-5)
                if svc_type == 3:
                    if pd.isna(case_status) or float(case_status) == 99:
                        current_errors.append({'col': 'Case_Status', 'msg': 'Mediation requires valid status (1-5)'})
            except:
                pass

        if current_errors:
            error_rows.append(index)
            error_log[index] = current_errors

    # --- E. Generate Report ---
    if not error_rows:
        print(f"Great! No data quality issues found in {len(df_raw)} records.")
    else:
        print(f"Found {len(set(error_rows))} rows with issues.")

        # Create Labeled DF
        df_labeled = df_raw.copy()
        for col, mapping in valid_codes.items():
            if col in df_labeled.columns:
                original = df_labeled[col].copy()
                numeric = pd.to_numeric(original, errors='coerce')
                df_labeled[col] = numeric.map(mapping).fillna(original)

        # Filter & Describe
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

            # Auto-fit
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