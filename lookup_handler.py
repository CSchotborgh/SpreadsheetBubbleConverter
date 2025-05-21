import pandas as pd
import os
import re

def load_master_lookup(file_path):
    """
    Load the Order Entry sheet from the Master Bubble Lookup file.
    
    Args:
        file_path: Path to the MasterBubbleUpLookup.xlsx file
        
    Returns:
        DataFrame containing the Order Entry pattern rows
    """
    try:
        # Attempt to read the Order Entry sheet
        df = pd.read_excel(file_path, sheet_name="Order Entry")
        return df
    except Exception as e:
        # If that fails, try to read the first sheet
        try:
            xlsx = pd.ExcelFile(file_path)
            first_sheet = xlsx.sheet_names[0]
            df = pd.read_excel(file_path, sheet_name=first_sheet)
            return df
        except Exception as e2:
            print(f"Error loading Master Lookup file: {str(e2)}")
            # Return an empty DataFrame with expected columns
            empty_df = pd.DataFrame()
            empty_df["Receptacle Type"] = []
            empty_df["Description"] = []
            empty_df["Voltage"] = []
            empty_df["Amperage"] = []
            empty_df["Phase"] = []
            empty_df["Whip Length"] = []
            empty_df["Location"] = []
            empty_df["Circuit ID"] = []
            empty_df["Panel"] = []
            return empty_df

def match_receptacle_to_order_entry(receptacle, master_df):
    """
    Find the matching row in the Master Order Entry sheet for a given receptacle type.
    
    Args:
        receptacle: The receptacle identifier to match
        master_df: DataFrame containing the Order Entry pattern rows
        
    Returns:
        Dictionary with the matching row data, or empty dict if no match
    """
    if master_df.empty:
        return {}
    
    # Look for exact matches in the Receptacle Type column
    receptacle_col = None
    
    # Try to find the column that contains receptacle types
    for col in master_df.columns:
        col_str = str(col).lower()
        if any(term in col_str for term in ["receptacle", "type", "model", "part"]):
            receptacle_col = col
            break
    
    # If we couldn't identify the column, check all columns
    if receptacle_col is None:
        for col in master_df.columns:
            matches = master_df[master_df[col].astype(str).str.contains(receptacle, regex=False, na=False)]
            if not matches.empty:
                return matches.iloc[0].to_dict()
    else:
        # Search in the identified column
        matches = master_df[master_df[receptacle_col].astype(str).str.contains(receptacle, regex=False, na=False)]
        if not matches.empty:
            return matches.iloc[0].to_dict()
    
    # If no exact match, try regex pattern matching
    pattern = re.escape(receptacle).replace("\\-", "[-]?")
    
    for col in master_df.columns:
        matches = master_df[master_df[col].astype(str).str.contains(pattern, regex=True, na=False)]
        if not matches.empty:
            return matches.iloc[0].to_dict()
    
    return {}

def extract_whip_length(row_data):
    """
    Extract whip length information from row data.
    
    Args:
        row_data: Dictionary containing row data
        
    Returns:
        String with whip length or empty string if not found
    """
    for key, value in row_data.items():
        key_str = str(key).lower()
        value_str = str(value)
        
        # Look for whip length in key names
        if any(term in key_str for term in ["whip", "length", "ft", "feet"]):
            if value_str and value_str.lower() != "nan":
                # Try to extract numeric values
                numbers = re.findall(r'\d+', value_str)
                if numbers:
                    return f"{numbers[0]}FT"
                return value_str
        
        # Look for whip length patterns in values (like "5FT", "10 ft", etc.)
        if re.search(r'\d+\s*(?:ft|feet|foot)', value_str.lower()):
            match = re.search(r'(\d+)\s*(?:ft|feet|foot)', value_str.lower())
            if match:
                return f"{match.group(1)}FT"
    
    return ""

def create_merged_entry(source_data, master_row, source_file, source_sheet):
    """
    Create a merged entry combining source data with master template.
    
    Args:
        source_data: Dictionary with source row data
        master_row: Dictionary with master template row data
        source_file: Source file name
        source_sheet: Source sheet name
        
    Returns:
        Dictionary with merged data
    """
    # Start with master template
    merged = {}
    
    # If master_row is empty, create a basic structure
    if not master_row:
        merged = {
            "Receptacle Type": "",
            "Description": "",
            "Voltage": "",
            "Amperage": "",
            "Phase": "",
            "Whip Length": "",
            "Location": "",
            "Circuit ID": "",
            "Panel": "",
            "Source File": source_file,
            "Source Sheet": source_sheet
        }
    else:
        # Convert all keys to strings and copy values
        for key, value in master_row.items():
            if pd.isna(value):
                merged[str(key)] = ""
            else:
                merged[str(key)] = str(value)
    
    # Add source information
    merged["Source File"] = source_file
    merged["Source Sheet"] = source_sheet
    
    # Extract whip length from source data
    whip_length = extract_whip_length(source_data)
    if whip_length:
        merged["Whip Length"] = whip_length
    
    # Try to extract location, circuit ID, and panel information
    for key, value in source_data.items():
        if pd.isna(value):
            continue
            
        key_str = str(key).lower()
        value_str = str(value)
        
        if any(term in key_str for term in ["location", "room", "area"]):
            merged["Location"] = value_str
        elif any(term in key_str for term in ["circuit", "ckt"]):
            merged["Circuit ID"] = value_str
        elif "panel" in key_str:
            merged["Panel"] = value_str
    
    return merged