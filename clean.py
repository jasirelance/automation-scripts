import pandas as pd
import re
import numpy as np

def clean_phone_number(value):
    """
    Clean phone number by removing spaces, +, -, : and converting to numeric
    """
    if pd.isna(value) or value == '':
        return np.nan
    
    # Convert to string if it's not already
    value_str = str(value).strip()
    
    # Remove +, -, :, spaces, and any other non-digit characters
    cleaned = re.sub(r'[^\d]', '', value_str)
    
    # If after cleaning it's empty, return NaN
    if cleaned == '':
        return np.nan
    
    # Keep as string for better matching (don't convert to int)
    # This preserves leading zeros and avoids scientific notation issues
    return cleaned

def get_last_10_digits(phone_number):
    """
    Get last 10 digits of phone number, or full number if ≤10 digits
    """
    if pd.isna(phone_number):
        return np.nan
    
    # Convert to string and remove any non-digit characters
    phone_str = str(phone_number)
    digits_only = re.sub(r'[^\d]', '', phone_str)
    
    # Now take the last 10 digits from the cleaned digits
    if len(digits_only) <= 10:
        return digits_only
    else:
        return digits_only[-10:]

def get_matching_formats(phone_number):
    """
    Get both local and international formats for matching
    Returns a list of possible formats to check
    """
    if pd.isna(phone_number):
        return []
    
    phone_str = str(phone_number)
    # Remove any non-digit characters
    digits_only = re.sub(r'[^\d]', '', phone_str)
    
    formats = []
    
    if len(digits_only) == 10:
        # Local format: add both local and international
        formats.append(digits_only)
        formats.append('91' + digits_only)
    elif len(digits_only) == 12 and digits_only.startswith('91'):
        # International format: add both international and local
        formats.append(digits_only)
        formats.append(digits_only[2:])  # Remove 91 prefix
    elif len(digits_only) > 10:
        # Take last 10 digits and create both formats
        last_10 = digits_only[-10:]
        formats.append(last_10)
        formats.append('91' + last_10)
        # Also add the original number if it's reasonable length
        if len(digits_only) <= 12:
            formats.append(digits_only)
    else:
        # For numbers < 10 digits, just add as is
        formats.append(digits_only)
    
    return formats

def match_phone_numbers_with_erp():
    """
    Match phone numbers from NewAdmissionSheet with ERP2025 using regex search for last 10 digits
    If ANY number from NewAdmissionSheet matches ANY number from ERP2025, mark as matched
    """
    try:
        print("Reading Excel file for phone number matching...")
        
        # Read NewAdmissionSheet (cleaned data)
        new_admission_df = pd.read_excel('25-26 DATA_cleaned.xlsx', sheet_name='NewAdmissionSheet')
        print(f"Loaded NewAdmissionSheet: {len(new_admission_df)} rows")
        
        # Read ERP2025 sheet
        erp_df = pd.read_excel('25-26 DATA.xlsx', sheet_name='ERP2025', header=1)
        print(f"Loaded ERP2025: {len(erp_df)} rows")
        
        # Get phone columns from ERP2025 - use the actual column names found
        erp_phone_cols = ['Phone', 'Whatsapp', 'Parent Phone']
        print(f"ERP2025 phone columns: {erp_phone_cols}")
        
        # Phone columns to check in NewAdmissionSheet
        check_columns = ['phone', 'whatsapp NUMBER', 'PARENT NO']
        
        # Create a single match status column for the entire row
        match_col_name = 'ERP_Match_Status'
        new_admission_df[match_col_name] = "not in erpdata"
        
        print(f"\nProcessing matching for all phone columns combined...")
        
        # Debug: Check first few ERP numbers
        print("\n=== DEBUG: First 10 ERP Phone numbers ===")
        for i, erp_phone in enumerate(erp_df['Phone'].dropna().head(10)):
            print(f"ERP Phone {i}: {erp_phone}")
        
        # Debug: Check if we can find any simple matches
        print("\n=== DEBUG: Testing simple matching ===")
        test_phone = "97334068577"
        test_last_10 = get_last_10_digits(test_phone)
        print(f"Test phone: {test_phone}, Last 10: {test_last_10}")
        
        # Check first 20 ERP numbers for this test phone
        for i, erp_phone in enumerate(erp_df['Phone'].dropna().head(20)):
            erp_last_10 = get_last_10_digits(erp_phone)
            if erp_last_10 == test_last_10:
                print(f"  ✓ MATCH: {erp_phone} matches {test_phone}")
            elif str(test_last_10) in str(erp_phone):
                print(f"  ✓ PARTIAL: {erp_phone} contains {test_last_10}")
            else:
                print(f"  ✗ NO MATCH: {erp_phone} vs {test_last_10}")
        
        # Check each row in NewAdmissionSheet
        match_count = 0
        debug_count = 0  # Only debug first 10 rows
        total_phone_numbers_checked = 0
        total_erp_numbers_checked = 0
        
        for idx, row in new_admission_df.iterrows():
            found_match = False
            
            # Get all phone numbers from this row (all 3 columns)
            row_phone_numbers = []
            for col in check_columns:
                if col in new_admission_df.columns and pd.notna(row[col]):
                    row_phone_numbers.append(row[col])
            
            # Count total phone numbers
            total_phone_numbers_checked += len(row_phone_numbers)
            
            # If this row has any phone numbers, check for matches
            if row_phone_numbers:
                # Only show debug for first few rows to avoid spam
                if debug_count < 5:
                    print(f"\n=== DEBUG Row {idx} ===")
                    print(f"Phone numbers: {row_phone_numbers}")
                    debug_count += 1
                
                # Check each phone number from this row
                for phone in row_phone_numbers:
                    if pd.notna(phone):
                        # Get last 10 digits for regex search
                        last_10 = get_last_10_digits(phone)
                        
                        if last_10:
                            # Create extremely flexible matching patterns
                            # Since ERP numbers have country code (91) and are longer
                            patterns = [
                                str(last_10),  # Exact last 10 digits anywhere
                                str(last_10)[-8:],  # Last 8 digits (for cases with country codes)
                                str(last_10)[-9:],  # Last 9 digits
                                str(last_10)[-7:],  # Last 7 digits (very flexible)
                                str(last_10)[-6:],  # Last 6 digits (very flexible)
                                str(last_10)[-5:],  # Last 5 digits (extremely flexible)
                                str(phone),  # The original phone number as-is
                                str(phone)[-8:],  # Last 8 digits of original
                                str(phone)[-9:]   # Last 9 digits of original
                            ]
                            
                            print(f"  Phone: {phone}, Last 10: {last_10}, Patterns: {patterns}")
                            
                            # Search in ALL ERP columns using extremely flexible matching
                            for erp_col in erp_phone_cols:
                                if erp_col in erp_df.columns:
                                    for erp_phone in erp_df[erp_col].dropna():
                                        total_erp_numbers_checked += 1
                                        erp_phone_str = str(erp_phone)  # Keep original format
                                        
                                        # Get last 10 digits of ERP phone for comparison
                                        erp_last_10 = get_last_10_digits(erp_phone)
                                        
                                        # Check if last 10 digits match (this is the key fix!)
                                        if erp_last_10 and last_10 and erp_last_10 == last_10:
                                            found_match = True
                                            print(f"    ✓ MATCH FOUND (last 10 digits): {erp_phone} in {erp_col}")
                                            break
                                        
                                        # Try different pattern matches - ANY match counts
                                        for pattern in patterns:
                                            if pattern in erp_phone_str:  # Use simple 'in' instead of regex
                                                found_match = True
                                                print(f"    ✓ MATCH FOUND: {erp_phone} in {erp_col} using pattern {pattern}")
                                                break
                                        
                                        # Also check reverse - if ERP phone appears in our phone
                                        if str(erp_phone) in str(phone):
                                            found_match = True
                                            print(f"    ✓ MATCH FOUND (reverse): {erp_phone} in {erp_col}")
                                            break
                                        
                                        if found_match:
                                            break
                                    if found_match:
                                        break
                            # Don't break here - continue checking other phone numbers in this row
                
                if found_match:
                    print(f"  → Row {idx} MATCHED")
                else:
                    print(f"  → Row {idx} NO MATCH")
                
                # Show match count for this row (only for debug rows)
                if debug_count <= 5:
                    print(f"  → Row {idx} phone numbers checked: {len(row_phone_numbers)}")
            
            # If ANY match was found in this row, mark it as matched
            if found_match:
                new_admission_df.at[idx, match_col_name] = "match found"
                match_count += 1
        
        print(f"\nTotal rows with matches: {match_count} out of {len(new_admission_df)}")
        print(f"Total phone numbers checked: {total_phone_numbers_checked}")
        print(f"Total ERP numbers checked: {total_erp_numbers_checked}")
        
        # Save the updated data with match column
        output_filename = '25-26 DATA_with_ERP_matches.xlsx'
        print(f"\nSaving data with ERP matches to {output_filename}...")
        
        with pd.ExcelWriter(output_filename, engine='openpyxl') as writer:
            new_admission_df.to_excel(writer, sheet_name='NewAdmissionSheet', index=False)
            
            # Also save the cleaned ERP2025 sheet
            try:
                erp_cleaned_df = pd.read_excel('25-26 DATA_cleaned.xlsx', sheet_name='ERP2025')
                erp_cleaned_df.to_excel(writer, sheet_name='ERP2025', index=False)
                print("✓ ERP2025 sheet preserved in final output")
            except Exception as e:
                print(f"Warning: Could not preserve ERP2025 sheet: {e}")
        
        print(f"Successfully saved data with ERP matches to {output_filename}")
        
        # Show summary
        print("\nSummary of ERP matching:")
        match_stats = new_admission_df[match_col_name].value_counts()
        for status, count in match_stats.items():
            print(f"  {status}: {count}")
        
    except Exception as e:
        print(f"Error: {e}")
        import traceback
        traceback.print_exc()

def clean_erp2025_formatting(erp_df):
    """
    Clean formatting issues in ERP2025 sheet
    - Convert scientific notation to regular numbers
    - Clean phone numbers
    - Fix truncated emails
    """
    print("Cleaning ERP2025 formatting...")
    
    # The ERP2025 sheet has unnamed columns, so we need to find the right columns
    # Based on the data structure, we can identify columns by their content
    
    # Find phone-related columns by looking for columns with phone number patterns
    phone_cols = []
    email_col = None
    
    for col in erp_df.columns:
        if erp_df[col].dtype == 'object':
            # Check if this column contains phone numbers (look for patterns)
            sample_values = erp_df[col].dropna().astype(str).head(10)
            if any(re.search(r'\d{10,}', str(val)) for val in sample_values):
                phone_cols.append(col)
                print(f"Found phone column: {col}")
        
        # Check if this column contains emails
        if erp_df[col].dtype == 'object':
            sample_values = erp_df[col].dropna().astype(str).head(10)
            if any('@' in str(val) for val in sample_values):
                email_col = col
                print(f"Found email column: {col}")
    
    print(f"Phone columns found: {phone_cols}")
    print(f"Email column found: {email_col}")
    
    # Clean phone columns
    for col in phone_cols:
        print(f"Cleaning {col}...")
        
        # Convert scientific notation to regular numbers
        for idx, value in enumerate(erp_df[col]):
            if pd.notna(value):
                # Convert scientific notation to integer
                if isinstance(value, float) and 'e' in str(value).lower():
                    try:
                        erp_df.at[idx, col] = int(value)
                        print(f"Converted {value} to {int(value)}")
                    except (ValueError, OverflowError):
                        # If conversion fails, keep original
                        pass
    
    # Clean email column if it exists
    if email_col:
        print(f"Cleaning {email_col}...")
        # Remove any obvious truncation artifacts
        erp_df[email_col] = erp_df[email_col].astype(str).str.replace(r'@$', '', regex=True)
    
    return erp_df

def clean_excel_phone_numbers():
    """
    Clean phone numbers in the Excel file
    """
    try:
        # Read the Excel file, starting from row 2 (index 1) since header is on row 2
        print("Reading Excel file...")
        df = pd.read_excel('25-26 DATA.xlsx', sheet_name='NewAdmissionSheet', header=1)
        
        print(f"Loaded {len(df)} rows of data")
        print("Columns found:", list(df.columns))
        
        # Find columns that might contain phone numbers
        phone_columns = []
        for col in df.columns:
            col_lower = str(col).lower()
            if any(keyword in col_lower for keyword in ['phone', 'whatsapp', 'parent', 'no', 'number', 'mobile']):
                phone_columns.append(col)
        
        print(f"Phone-related columns found: {phone_columns}")
        
        if not phone_columns:
            print("No phone-related columns found. Please check column names.")
            return
        
        # Clean each phone column
        for col in phone_columns:
            print(f"Cleaning column: {col}")
            
            # Show sample of original values
            print(f"Sample original values in {col}:")
            print(df[col].head(10))
            
            # Clean the phone numbers
            df[col] = df[col].apply(clean_phone_number)
            
            # Show sample of cleaned values
            print(f"Sample cleaned values in {col}:")
            print(df[col].head(10))
            
            # Count non-null values
            non_null_count = df[col].notna().sum()
            print(f"Non-null values in {col}: {non_null_count}")
        
        # Save the cleaned data with both sheets
        output_filename = '25-26 DATA_cleaned.xlsx'
        print(f"\nSaving cleaned data to {output_filename}...")
        
        with pd.ExcelWriter(output_filename, engine='openpyxl') as writer:
            # Save cleaned NewAdmissionSheet
            df.to_excel(writer, sheet_name='NewAdmissionSheet', index=False)
            
            # Also save the cleaned ERP2025 sheet
            try:
                erp_df = pd.read_excel('25-26 DATA.xlsx', sheet_name='ERP2025')
                # Clean ERP2025 formatting
                erp_df = clean_erp2025_formatting(erp_df)
                erp_df.to_excel(writer, sheet_name='ERP2025', index=False)
                print("✓ ERP2025 sheet cleaned and preserved in cleaned file")
            except Exception as e:
                print(f"Warning: Could not preserve ERP2025 sheet: {e}")
        
        print(f"Successfully saved cleaned data to {output_filename}")
        
        # Show summary statistics
        print("\nSummary of cleaned data:")
        for col in phone_columns:
            print(f"{col}: {df[col].notna().sum()} valid numbers out of {len(df)} total rows")
        
    except Exception as e:
        print(f"Error: {e}")
        print("Please make sure:")
        print("1. The file '25-26 DATA.xlsx' exists in the current directory")
        print("2. It has a sheet named 'NewAdmissionSheet'")
        print("3. The header is on row 2 and data starts from row 3")

if __name__ == "__main__":
    # First clean the phone numbers
    clean_excel_phone_numbers()
    
    # Then match with ERP2025
    print("\n" + "="*50)
    print("STARTING ERP PHONE NUMBER MATCHING")
    print("="*50)
    match_phone_numbers_with_erp()