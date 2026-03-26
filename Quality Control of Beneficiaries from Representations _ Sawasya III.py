import pandas as pd
import os
from datetime import datetime

# openpyxl is used by the writer, but we don't need to import it directly

# --- 1. DEFINE FILE PATHS ---
input_file_path = r'C:\Yousef\Sawasya III\Data of Results\Data of Beneficiaries\Combined data of legal representations.xlsx'
partner_labels_path = r'C:\Yousef\Sawasya III\Data of Results\Data of Beneficiaries\Partner_Labels.xlsx'
code_labels_path = r'C:\Yousef\Sawasya III\Templates and metadata\Codes and Labels for Python\Code and Labels of Legal Representation.xlsx'

# Updated output file name
output_file_path = r'C:\Yousef\Sawasya III\Data Analysis and visualizations\Quality Control of Beneficiaries data\Data_Quality_Control_Report_LABELED_Sawasya III.xlsx'


# --- 2. DEFINE HELPER FUNCTIONS ---

def highlight_errors(row, error_log_map):
    """
    Applies a red background style to cells that were flagged in the error log.
    """
    styles = [''] * len(row)
    if row.name in error_log_map:
        errors_for_this_row = error_log_map[row.name]
        for err in errors_for_this_row:
            try:
                col_name = err['col']
                col_index = row.index.get_loc(col_name)
                styles[col_index] = 'background-color: #FFC7CE; color: #9C0006'
            except KeyError:
                pass
    return styles


def load_all_label_maps(file_path):
    """
    Loads all sheets from the 'Code and Labels' Excel file
    and turns each one into a mapping dictionary.
    """
    print(f"Loading code-label maps from: {file_path}...")
    all_maps = {}
    try:
        xls = pd.ExcelFile(file_path)
        for sheet_name in xls.sheet_names:
            df_sheet = pd.read_excel(xls, sheet_name=sheet_name)
            if 'Code' in df_sheet.columns and 'Label' in df_sheet.columns:
                df_sheet['Code'] = pd.to_numeric(df_sheet['Code'], errors='coerce')
                df_sheet = df_sheet.dropna(subset=['Code', 'Label'])
                code_map = pd.Series(df_sheet['Label'].values, index=df_sheet['Code']).to_dict()
                all_maps[sheet_name] = code_map
        print(f"Successfully loaded {len(all_maps)} label maps.")
        return all_maps
    except Exception as e:
        print(f"Error loading label file: {e}")
        return None


# --- 3. MAIN SCRIPT ---
try:
    # --- A. File Checks ---
    if not os.path.exists(input_file_path):
        print(f"ERROR: Main data file not found: {input_file_path}")
        exit()
    if not os.path.exists(partner_labels_path):
        print(f"ERROR: Partner labels file not found: {partner_labels_path}")
        exit()
    if not os.path.exists(code_labels_path):
        print(f"ERROR: Code/Label file not found: {code_labels_path}")
        exit()

    # --- B. Load Main Data (RAW) ---
    print(f"Loading main data from: {input_file_path} (This may take a moment)")
    df_raw = pd.read_excel(input_file_path, keep_default_na=False)
    print(f"Data loaded. Found {len(df_raw)} total records.")

    # --- C. *** NEW: Filter for 2024 and 2025 data ONLY *** ---
    df_raw['Year_Numeric'] = pd.to_numeric(df_raw['Year'], errors='coerce')
    initial_count = len(df_raw)
    df_raw = df_raw[df_raw['Year_Numeric'] >= 2024].copy()
    filtered_count = len(df_raw)
    print(f"Filtered data to 2024-2025. Kept {filtered_count} records (removed {initial_count - filtered_count}).")
    df_raw.reset_index(drop=True, inplace=True)  # Reset index for clean processing

    # --- D. Load ALL Label Maps ---
    all_label_maps = load_all_label_maps(code_labels_path)
    if all_label_maps is None:
        print("Could not load label maps. Exiting.")
        exit()

    print(f"Loading partner labels from: {partner_labels_path}")
    df_labels = pd.read_excel(partner_labels_path)
    df_labels['Code'] = pd.to_numeric(df_labels['Code'], errors='coerce')
    df_labels = df_labels.dropna(subset=['Code'])
    partner_map = pd.Series(df_labels['Label'].values, index=df_labels['Code']).to_dict()
    all_label_maps['Partner'] = partner_map
    print("All label maps loaded.")

    # --- E. Prepare a copy of data for checking ---
    # (This copy is now already filtered by year)
    df_check = df_raw.copy()

    print("Converting columns to numeric for checking...")
    for col in df_check.columns:
        if col in all_label_maps:
            df_check[col] = pd.to_numeric(df_check[col], errors='coerce')

    df_check['Date_Filed_dt'] = pd.to_datetime(df_check['Date_Filed'], errors='coerce')
    df_check['Date_Closed_dt'] = pd.to_datetime(df_check['Date_Closed'], errors='coerce')

    # --- F. Define Logical Rule Codes ---
    wb_gov_codes = list(range(1, 13))  # 1-12
    gs_gov_codes = list(range(13, 18))  # 13-17
    wb_area_codes = [1, 2, 3, 4]
    gs_area_code = [5]
    na_code = 99

    # --- G. Perform Quality Checks ---
    error_rows = []
    error_log = {}

    print(f"Starting data quality check on {len(df_check)} filtered rows...")
    for index, row_check in df_check.iterrows():
        current_row_errors = []
        row_raw = df_raw.loc[index]

        # (All logical checks remain identical to Version 15)
        # === Rule: Governorate vs. Area Classification ===
        if row_check['Governorate'] in wb_gov_codes and row_check['Area_Classification'] in gs_area_code:
            current_row_errors.append(
                {'col': 'Area_Classification', 'msg': 'Gov. is West Bank, but Area is Gaza Strip'})
        if row_check['Governorate'] in gs_gov_codes and row_check['Area_Classification'] in wb_area_codes:
            current_row_errors.append(
                {'col': 'Area_Classification', 'msg': 'Gov. is Gaza Strip, but Area is West Bank'})

        # === Rule: Case Status vs. Results (Checks for 99 vs Blank) ===
        case_status = row_check['Case_Status']

        if case_status == 1 and row_check['Judged_Result'] == na_code:
            current_row_errors.append(
                {'col': 'Judged_Result', 'msg': 'Case is "Judged" but Result is "Not Applicable"'})
        if case_status != 1 and row_check['Judged_Result'] != na_code and not pd.isna(row_check['Judged_Result']):
            current_row_errors.append({'col': 'Judged_Result', 'msg': 'Case is not "Judged" but Result is filled in'})
        if case_status != 1 and pd.isna(row_check['Judged_Result']):
            current_row_errors.append(
                {'col': 'Judged_Result', 'msg': 'Case is not "Judged" but Result is blank (should be 99)'})
        if case_status == 2 and row_check['Reconciled_Reason'] == na_code:
            current_row_errors.append(
                {'col': 'Reconciled_Reason', 'msg': 'Case is "Reconciled" but Reason is "Not Applicable"'})
        if case_status != 2 and row_check['Reconciled_Reason'] != na_code and not pd.isna(
                row_check['Reconciled_Reason']):
            current_row_errors.append(
                {'col': 'Reconciled_Reason', 'msg': 'Case is not "Reconciled" but Reason is filled in'})
        if case_status != 2 and pd.isna(row_check['Reconciled_Reason']):
            current_row_errors.append(
                {'col': 'Reconciled_Reason', 'msg': 'Case is not "Reconciled" but Reason is blank (should be 99)'})
        if case_status == 5 and row_check['Withdrawn_Reason'] == na_code:
            current_row_errors.append(
                {'col': 'Withdrawn_Reason', 'msg': 'Case is "Withdrawn" but Reason is "Not Applicable"'})
        if case_status != 5 and row_check['Withdrawn_Reason'] != na_code and not pd.isna(row_check['Withdrawn_Reason']):
            current_row_errors.append(
                {'col': 'Withdrawn_Reason', 'msg': 'Case is not "Withdrawn" but Reason is filled in'})
        if case_status != 5 and pd.isna(row_check['Withdrawn_Reason']):
            current_row_errors.append(
                {'col': 'Withdrawn_Reason', 'msg': 'Case is not "Withdrawn" but Reason is blank (should be 99)'})

        # === Rule: Admin (1) vs. Judicial (2) (Checks for 99 vs Blank) ===
        admin_judicial = row_check['Admin_Judicial']

        if admin_judicial == 1:
            if row_check['Admin_Body'] == na_code:
                current_row_errors.append(
                    {'col': 'Admin_Body', 'msg': 'Type is "Admin" but Admin_Body is "Not Applicable"'})
            if row_check['Court_Type'] != na_code and not pd.isna(row_check['Court_Type']):
                current_row_errors.append({'col': 'Court_Type', 'msg': 'Type is "Admin" but Court_Type is filled in'})
            if pd.isna(row_check['Court_Type']):
                current_row_errors.append(
                    {'col': 'Court_Type', 'msg': 'Type is "Admin" but Court_Type is blank (should be 99)'})
            if pd.isna(row_check['FamilyCourts_Case_Type']):
                current_row_errors.append({'col': 'FamilyCourts_Case_Type',
                                           'msg': 'Type is "Admin" but FamilyCourt type is blank (should be 99)'})
            if pd.isna(row_check['RegularCourts_Case_Type']):
                current_row_errors.append({'col': 'RegularCourts_Case_Type',
                                           'msg': 'Type is "Admin" but RegularCourt type is blank (should be 99)'})

        if admin_judicial == 2:
            if row_check['Admin_Body'] != na_code and not pd.isna(row_check['Admin_Body']):
                current_row_errors.append(
                    {'col': 'Admin_Body', 'msg': 'Type is "Judicial" but Admin_Body is filled in'})
            if pd.isna(row_check['Admin_Body']):
                current_row_errors.append(
                    {'col': 'Admin_Body', 'msg': 'Type is "Judicial" but Admin_Body is blank (should be 99)'})
            if row_check['Court_Type'] == na_code:
                current_row_errors.append(
                    {'col': 'Court_Type', 'msg': 'Type is "Judicial" but Court_Type is "Not Applicable"'})
            family_na = (row_check['FamilyCourts_Case_Type'] == na_code or pd.isna(row_check['FamilyCourts_Case_Type']))
            regular_na = (row_check['RegularCourts_Case_Type'] == na_code or pd.isna(
                row_check['RegularCourts_Case_Type']))
            if not family_na and not regular_na:
                current_row_errors.append({'col': 'FamilyCourts_Case_Type',
                                           'msg': 'Type is "Judicial" but *both* Family and Regular court types are filled in'})
                current_row_errors.append({'col': 'RegularCourts_Case_Type',
                                           'msg': 'Type is "Judicial" but *both* Family and Regular court types are filled in'})
            if family_na and regular_na:
                current_row_errors.append({'col': 'FamilyCourts_Case_Type',
                                           'msg': 'Type is "Judicial" but *neither* Family nor Regular court type is filled in'})
                current_row_errors.append({'col': 'RegularCourts_Case_Type',
                                           'msg': 'Type is "Judicial" but *neither* Family nor Regular court type is filled in'})

        # === Rule: Invalid Codes (Check all mapped cols) ===
        for col_name, valid_map in all_label_maps.items():
            if col_name in row_raw.index:
                valid_codes = valid_map.keys()
                original_value = row_raw[col_name]
                if original_value is None or original_value == '' or pd.isna(original_value):
                    continue
                numeric_value = pd.to_numeric(original_value, errors='coerce')
                if pd.isna(numeric_value):
                    current_row_errors.append(
                        {'col': col_name, 'msg': f'Invalid value: "{original_value}" is not a valid numeric code.'})
                elif numeric_value not in valid_codes:
                    current_row_errors.append({'col': col_name,
                                               'msg': f'Invalid code: {numeric_value} is not a valid choice for this column.'})

        # === Rule: Date Logic (Date_Closed vs Date_Filed) ===
        if not pd.isna(row_check['Date_Filed_dt']) and not pd.isna(row_check['Date_Closed_dt']):
            if row_check['Date_Closed_dt'] < row_check['Date_Filed_dt']:
                current_row_errors.append({'col': 'Date_Closed', 'msg': 'Date_Closed is earlier than Date_Filed'})
                current_row_errors.append({'col': 'Date_Filed', 'msg': 'Date_Filed is later than Date_Closed'})

        # === Rule: Check for 99 in Date_Closed ===
        original_date_closed = str(row_raw['Date_Closed']).strip()
        if original_date_closed == '99' or original_date_closed == '99.0':
            current_row_errors.append(
                {'col': 'Date_Closed', 'msg': 'Invalid value: "99" is not allowed. Leave blank if not closed.'})

        # --- H. Log Errors if Found ---
        if current_row_errors:
            error_rows.append(index)
            error_log[index] = current_row_errors

    print(f"Check complete. Found {len(set(error_rows))} rows with data quality issues.")

    # --- I. Handle No Errors ---
    if not error_rows:
        print("Congratulations! No data quality issues were found on 2024-2025 data.")
    else:
        # --- J. Create FINAL Labeled DataFrame ---
        df_labeled = df_raw.copy()

        # --- K. Apply All Cleaning & Labeling to the DataFrame ---
        print("Processing 'Age' column...")
        if 'Age' in df_labeled.columns:
            today = pd.to_datetime('2025-10-23')
            original_age = df_labeled['Age'].copy()
            numeric_age = pd.to_numeric(original_age, errors='coerce')
            dob_dates = pd.to_datetime(original_age, errors='coerce', dayfirst=True)
            calculated_age = (today - dob_dates).dt.days / 365.25
            df_labeled['Age'] = numeric_age.fillna(calculated_age)
            df_labeled['Age'] = df_labeled['Age'].round(0).astype('Int64')

        print("Formatting date columns...")
        for col in ['Date_Filed', 'Date_Closed']:
            if col in df_labeled.columns:
                df_labeled[col] = df_labeled[col].replace(['99', 99, 99.0], pd.NaT)
                date_series = pd.to_datetime(df_labeled[col], errors='coerce')
                df_labeled[col] = date_series.dt.strftime('%B %Y').fillna('N/A')

        print("Applying all code-to-label mappings...")
        for col_name, mapping in all_label_maps.items():
            if col_name in df_labeled.columns:
                original_col_data = df_labeled[col_name].copy()
                numeric_col = pd.to_numeric(original_col_data, errors='coerce')
                mapped_col = numeric_col.map(mapping)
                df_labeled[col_name] = mapped_col.fillna(original_col_data)
        print("All labels applied.")

        # --- L. Create the Final Report from Labeled Data ---
        unique_error_rows = sorted(list(set(error_rows)))
        df_report = df_labeled.loc[unique_error_rows].copy()


        # --- M. Add Error Description Column ---
        def format_error_msgs(row_index):
            errors = error_log.get(row_index, [])
            unique_msgs = []
            seen = set()
            for err in errors:
                msg_tuple = (err['col'], err['msg'])
                if msg_tuple not in seen:
                    unique_msgs.append(f"({err['col']}: {err['msg']})")
                    seen.add(msg_tuple)
            return "; ".join(unique_msgs)


        df_report['Error_Description'] = df_report.index.map(format_error_msgs)

        # --- N. *** NEW: Apply Styling and Save with Formatting *** ---
        print("Applying highlighting to error cells...")
        styler = df_report.style.apply(
            highlight_errors,
            axis=1,
            error_log_map=error_log
        )

        output_dir = os.path.dirname(output_file_path)
        if not os.path.exists(output_dir):
            os.makedirs(output_dir)
            print(f"Created new folder: {output_dir}")

        # Use ExcelWriter to gain control over the worksheet
        print(f"Saving report to: {output_file_path}")
        with pd.ExcelWriter(output_file_path, engine='openpyxl') as writer:
            # Write the styled DataFrame
            styler.to_excel(writer, sheet_name='QC_Report', index=False)

            print("Applying final formatting (freeze panes and auto-fit)...")
            # Get the workbook and worksheet objects
            workbook = writer.book
            worksheet = workbook['QC_Report']

            # --- 1. Freeze the first row ---
            worksheet.freeze_panes = 'A2'

            # --- 2. Auto-fit columns ---
            for column_cells in worksheet.columns:
                max_length = 0
                column_letter = column_cells[0].column_letter

                # Check header length
                if column_cells[0].value:
                    max_length = len(str(column_cells[0].value))

                # Check data cells in that column
                for cell in column_cells[1:]:  # Skip header
                    try:
                        if cell.value:
                            cell_len = len(str(cell.value))
                            if cell_len > max_length:
                                max_length = cell_len
                    except:
                        pass

                # Set width (add a buffer, set min 10, max 70)
                adjusted_width = max(10, min(70, max_length + 2))
                worksheet.column_dimensions[column_letter].width = adjusted_width

        print("\nTask complete.")
        print(f"Generated file: {output_file_path}")

except Exception as e:
    print(f"An unexpected error occurred: {e}")