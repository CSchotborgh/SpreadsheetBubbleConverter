import pandas as pd
import os
import re

def get_sheet_names(file_path):
    """Get all sheet names from an Excel file."""
    try:
        xlsx = pd.ExcelFile(file_path)
        return xlsx.sheet_names
    except Exception as e:
        print(f"Error getting sheet names from {file_path}: {str(e)}")
        return []

def identify_receptacle_columns(df):
    """
    Identify columns that might contain receptacle numbers based on the common patterns.
    """
    receptacle_patterns = [
        r'460[CR][0-9]W',
        r'530[CR][0-9]W',
        r'560[CR][0-9]W',
        r'L[0-9]+-[0-9]+R',
        r'CS8[0-9]+[A-Z]',
        r'[0-9]+[A-Z][0-9]+[A-Z][0-9]'
    ]
    
    receptacle_columns = []
    
    # First, check column names
    for col in df.columns:
        col_str = str(col)
        if any(re.search(pattern, col_str) for pattern in receptacle_patterns):
            receptacle_columns.append(col)
    
    # If no columns were found by name, search for values in rows
    if not receptacle_columns:
        for col in df.columns:
            # Skip columns that are all NaN
            if df[col].isna().all():
                continue
                
            # Check if any value matches receptacle patterns
            values = df[col].astype(str)
            if any(values.str.contains('|'.join(receptacle_patterns), regex=True)):
                receptacle_columns.append(col)
    
    return receptacle_columns

def find_receptacles_in_dataframe(df, receptacle_list):
    """
    Find all rows containing receptacle numbers from the given list.
    
    Args:
        df: DataFrame to search in
        receptacle_list: List of receptacle numbers to find
        
    Returns:
        Dictionary mapping receptacles to rows containing them
    """
    results = {}
    
    # Convert list to regex pattern
    pattern = '|'.join(receptacle_list)
    
    # Search each column for receptacle numbers
    for col in df.columns:
        # Skip columns that are all NaN
        if df[col].isna().all():
            continue
            
        # Convert column to string for regex matching
        col_data = df[col].astype(str)
        
        # Find matches
        matches = col_data.str.contains(pattern, regex=True, na=False)
        
        if matches.any():
            # Get matching rows
            matching_rows = df[matches]
            
            # Identify which receptacle matched in each row
            for _, row in matching_rows.iterrows():
                for receptacle in receptacle_list:
                    cell_value = str(row[col])
                    if re.search(receptacle, cell_value):
                        if receptacle not in results:
                            results[receptacle] = []
                        results[receptacle].append(row.to_dict())
    
    return results

def analyze_excel_file(file_path, receptacle_list):
    """
    Analyze an Excel file to find receptacle numbers in any sheet.
    
    Args:
        file_path: Path to the Excel file
        receptacle_list: List of receptacle numbers to search for
        
    Returns:
        Dictionary mapping receptacles to data rows
    """
    all_results = {}
    
    try:
        # Get all sheet names
        sheet_names = get_sheet_names(file_path)
        
        for sheet in sheet_names:
            try:
                # Read the sheet
                df = pd.read_excel(file_path, sheet_name=sheet)
                
                # Find receptacles in this sheet
                sheet_results = find_receptacles_in_dataframe(df, receptacle_list)
                
                # Add sheet name to results
                for receptacle, rows in sheet_results.items():
                    if receptacle not in all_results:
                        all_results[receptacle] = []
                    
                    for row in rows:
                        # Convert any non-string keys to strings
                        row_dict = {}
                        for k, v in row.items():
                            if not isinstance(k, str):
                                row_dict[str(k)] = v
                            else:
                                row_dict[k] = v
                        
                        row_dict['_source_sheet'] = sheet
                        row_dict['_source_file'] = os.path.basename(file_path)
                        all_results[receptacle].append(row_dict)
            except Exception as e:
                print(f"Error processing sheet {sheet} in {file_path}: {str(e)}")
    except Exception as e:
        print(f"Error processing file {file_path}: {str(e)}")
    
    return all_results

def analyze_master_bubble_lookup(file_path):
    """
    Analyze the Master Bubble Lookup file to understand its structure.
    
    Args:
        file_path: Path to the Master Bubble Lookup Excel file
        
    Returns:
        Dictionary with master bubble format information
    """
    bubble_format = {
        'column_structure': [],
        'receptacle_mapping': {}
    }
    
    try:
        # Get all sheet names
        sheet_names = get_sheet_names(file_path)
        
        # Assume the first sheet contains the main structure
        if sheet_names:
            main_sheet = sheet_names[0]
            df = pd.read_excel(file_path, sheet_name=main_sheet)
            
            # Get column structure
            bubble_format['column_structure'] = list(df.columns)
            
            # Check for receptacle mapping
            receptacle_columns = identify_receptacle_columns(df)
            
            if receptacle_columns:
                for col in receptacle_columns:
                    # Create mapping from receptacle to row index
                    for idx, value in df[col].dropna().items():
                        value_str = str(value).strip()
                        if value_str:
                            bubble_format['receptacle_mapping'][value_str] = idx
    except Exception as e:
        print(f"Error analyzing Master Bubble Lookup file: {str(e)}")
    
    return bubble_format

def transform_to_master_bubble(receptacle_data, master_bubble_format):
    """
    Transform found receptacle data to Master Bubble format.
    
    Args:
        receptacle_data: Dictionary mapping receptacles to data rows
        master_bubble_format: Dictionary with master bubble format information
        
    Returns:
        DataFrame in Master Bubble format
    """
    # Define Master Bubble Format columns
    master_columns = [
        'Receptacle Type', 'Description', 'Voltage', 'Amperage', 'Phase',
        'Location', 'Circuit ID', 'Panel', 'Notes', 
        'Source File', 'Source Sheet'
    ]
    
    result_rows = []
    
    # Process each receptacle and its data
    for receptacle, rows in receptacle_data.items():
        for row in rows:
            # Create a new row in master bubble format
            new_row = {col: '' for col in master_columns}
            
            # Fill in basic information
            new_row['Receptacle Type'] = receptacle
            new_row['Source File'] = row.get('_source_file', '')
            new_row['Source Sheet'] = row.get('_source_sheet', '')
            
            # Try to extract voltage, amperage, and phase from the receptacle code
            if receptacle.startswith('L'):
                # Format like L5-20R, L6-30R
                parts = receptacle.replace('L', '').replace('R', '').split('-')
                if len(parts) == 2:
                    voltage_code = parts[0]
                    amperage = parts[1]
                    
                    # Map voltage code to actual voltage
                    voltage_map = {
                        '5': '125', '6': '250', '7': '277',
                        '8': '480', '14': '125/250', '15': '250',
                        '16': '480', '18': '120/208', '21': '120/208',
                        '22': '277/480'
                    }
                    
                    new_row['Voltage'] = f"{voltage_map.get(voltage_code, voltage_code)}V"
                    new_row['Amperage'] = amperage
                    
                    # Determine phase based on code
                    if voltage_code in ['5', '6', '7']:
                        new_row['Phase'] = '1Φ'  # Single phase
                    elif voltage_code in ['8', '15', '16']:
                        new_row['Phase'] = '3Φ'  # Three phase
                    elif voltage_code in ['14', '18', '21', '22']:
                        new_row['Phase'] = '3Φ 4W'  # Three phase, 4 wire
                    
                    # Add description based on type
                    new_row['Description'] = f"Locking {new_row['Voltage']} {new_row['Amperage']}A {new_row['Phase']} Receptacle"
                    
            elif receptacle.startswith('CS'):
                # CS8264C, CS8364C format
                if '826' in receptacle:
                    new_row['Voltage'] = '250V'
                    new_row['Phase'] = '3Φ'
                elif '836' in receptacle:
                    new_row['Voltage'] = '250V'
                    new_row['Phase'] = '3Φ'
                
                # Try to extract amperage if it's in the pattern (assume last digit before letter)
                if re.search(r'CS\d+(\d)[A-Z]', receptacle):
                    amperage_match = re.search(r'CS\d+(\d)[A-Z]', receptacle)
                    if amperage_match:
                        amp_code = amperage_match.group(1)
                        amp_map = {'3': '30', '6': '60', '9': '100'}
                        new_row['Amperage'] = amp_map.get(amp_code, amp_code)
                
                new_row['Description'] = f"California Standard {new_row['Voltage']} {new_row['Amperage']}A {new_row['Phase']} Receptacle"
                
            elif receptacle.startswith(('460', '530', '560')):
                # 460C9W format
                voltage = receptacle[:3]
                config = receptacle[3:4]  # C or R
                amperage_code = receptacle[4:5]
                
                new_row['Voltage'] = f"{voltage}V"
                
                # Map amperage code to actual amperage
                amp_map = {'3': '30', '6': '60', '9': '100'}
                new_row['Amperage'] = amp_map.get(amperage_code, amperage_code)
                
                # Determine phase configuration
                if config == 'C':
                    new_row['Phase'] = '3Φ'  # Three phase
                    config_desc = "California"
                elif config == 'R':
                    new_row['Phase'] = '1Φ'  # Single phase
                    config_desc = "Standard"
                else:
                    config_desc = ""
                
                new_row['Description'] = f"{config_desc} {new_row['Voltage']} {new_row['Amperage']}A {new_row['Phase']} Receptacle"
            
            # Try to extract location, circuit, panel information from the source data
            for key, value in row.items():
                if isinstance(key, str):
                    key_lower = key.lower()
                    value_str = str(value)
                    
                    # Skip special fields and empty values
                    if key.startswith('_') or not value_str.strip():
                        continue
                        
                    # Map fields based on their names
                    if 'location' in key_lower or 'room' in key_lower:
                        new_row['Location'] = value_str
                    elif 'circuit' in key_lower or 'ckt' in key_lower:
                        new_row['Circuit ID'] = value_str
                    elif 'panel' in key_lower:
                        new_row['Panel'] = value_str
                    elif 'note' in key_lower or 'comment' in key_lower or 'description' in key_lower:
                        new_row['Notes'] += value_str + " "
            
            # Trim any trailing spaces in Notes
            new_row['Notes'] = new_row['Notes'].strip()
            
            result_rows.append(new_row)
    
    # Create DataFrame and ensure correct column order
    df = pd.DataFrame(result_rows)
    
    # Reorder columns to match master format
    for col in master_columns:
        if col not in df.columns:
            df[col] = ''
    
    return df[master_columns]

def get_receptacle_list():
    """Return the list of common receptacle patterns to search for."""
    return [
        '460C9W', '460R9W', '530C6W', '530R6W', '560C6W', '560C9W',
        'L5-20R', 'L5-30R', 'L6-15R', 'L6-20R', 'L6-30R', 
        'L15-20R', 'L15-30R', 'L21-20R', 'L21-30R', 'L22-20R', 'L22-30R',
        'CS8264C', 'CS8364C', 'CS8269A', 'CS8369A', '9C54U2'
    ]