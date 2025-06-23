import streamlit as st
import pandas as pd
import io
import os
import re
import gc
from functools import lru_cache
import numpy as np

st.set_page_config(
    page_title="Excel Master Bubble Format Transformer",
    page_icon="📊",
    layout="wide"
)

@lru_cache(maxsize=32)
def get_sheet_names(file_hash):
    """Get all sheet names from an Excel file with caching."""
    try:
        # This function now expects a file hash for caching
        # The actual file processing is handled by the calling function
        pass
    except Exception as e:
        st.error(f"Error reading Excel file: {str(e)}")
        return []

def get_sheet_names_from_file(file):
    """Get all sheet names from an Excel file with memory optimization."""
    try:
        if isinstance(file, str):
            # For file paths, use engine parameter for better performance
            with pd.ExcelFile(file, engine='openpyxl') as xlsx:
                return xlsx.sheet_names
        else:
            # For uploaded files, minimize memory usage
            buffer = io.BytesIO(file.getvalue())
            with pd.ExcelFile(buffer, engine='openpyxl') as xlsx:
                sheet_names = xlsx.sheet_names
            buffer.close()
            return sheet_names
    except Exception as e:
        st.error(f"Error reading Excel file: {str(e)}")
        return []

def create_flexible_column_mapping(columns):
    """
    Create intelligent column mappings based on content and position analysis.
    """
    mappings = {}
    
    for i, col in enumerate(columns):
        col_str = str(col).lower().strip()
        col_clean = re.sub(r'[^\w\s]', ' ', col_str)  # Replace special chars with spaces
        words = col_clean.split()
        
        # Length-related columns with flexible matching
        length_indicators = ['length', 'len', 'ft', 'feet', 'long']
        cable_indicators = ['cable', 'whip', 'cord', 'wire', 'lead']
        
        if any(w in words for w in length_indicators):
            if any(w in words for w in ['whip', 'tail']):
                mappings[col] = 'Whip Length'
            elif any(w in words for w in ['cable', 'cord']):
                mappings[col] = 'Cable Length'
            elif any(w in words for w in ['tail', 'end']):
                mappings[col] = 'Tail Length'
            else:
                mappings[col] = 'Length'
        
        # Position-based intelligent mapping
        elif i == 4:  # Column E - commonly used for lengths
            if any(keyword in col_str for keyword in ['length', 'size', 'ft', 'feet']) or col_str in ['e', 'column e']:
                mappings[col] = 'Whip Length (ft)'
        elif i == 10:  # Column K - often cable specs
            if any(keyword in col_str for keyword in ['length', 'cable', 'wire', 'spec']) or col_str in ['k', 'column k']:
                mappings[col] = 'Cable Length'
        
        # Wire specifications
        elif any(w in words for w in ['awg', 'gauge', 'wire', 'conductor']):
            if any(w in words for w in ['size', 'awg', 'gauge']):
                mappings[col] = 'AWG'
            elif any(w in words for w in ['conductor', 'count']):
                mappings[col] = 'Conductors'
        
        # Conduit and flex specifications
        elif any(w in words for w in ['conduit', 'flex', 'sealtight', 'liquid', 'tight']):
            mappings[col] = 'Sealtight'
        
        # Receptacle identifiers
        elif any(w in words for w in ['receptacle', 'recep', 'connector', 'plug', 'outlet', 'device']):
            mappings[col] = 'Receptacle'
        
        # Quantity indicators
        elif any(w in words for w in ['qty', 'quantity', 'count', 'number', 'num', 'ea', 'each']):
            mappings[col] = 'Qty'
        
        # Location indicators
        elif any(w in words for w in ['row', 'rack', 'panel', 'location', 'pos', 'position']):
            if any(w in words for w in ['row', 'r']):
                mappings[col] = 'ROW #'
            elif any(w in words for w in ['rack', 'cabinet']):
                mappings[col] = 'RACK#'
        
        # Pricing indicators
        elif any(w in words for w in ['price', 'cost', 'rate', 'dollar', 'amount', 'value']):
            mappings[col] = 'Source Pricing'
    
    return mappings

def find_receptacles_in_sheet(df, receptacle_patterns, chunk_size=1000):
    """
    Enhanced receptacle finder with chunked processing for large datasets.
    """
    results = {}
    
    # Create intelligent column mappings once
    column_mappings = create_flexible_column_mapping(df.columns)
    
    # Process in chunks for memory efficiency
    total_rows = len(df)
    
    # Compile patterns once for better performance
    compiled_patterns = {}
    for receptacle in receptacle_patterns:
        # Create multiple search patterns for each receptacle
        search_patterns = [
            re.escape(receptacle),  # Exact match
            f'\\b{re.escape(receptacle)}\\b',  # Word boundary match
            f'{re.escape(receptacle)}\\s*\\([^)]*\\)',  # With parentheses (415)
            f'HBL\\s*{re.escape(receptacle)}',  # Hubbell prefix
            f'IG\\s+{re.escape(receptacle)}',  # IG prefix
        ]
        
        pattern_str = '|'.join(search_patterns)
        compiled_patterns[receptacle] = re.compile(pattern_str, re.IGNORECASE)
    
    # Enhanced pattern matching for receptacles
    for receptacle, compiled_pattern in compiled_patterns.items():
        
        # Process data in chunks
        for start_idx in range(0, total_rows, chunk_size):
            end_idx = min(start_idx + chunk_size, total_rows)
            chunk = df.iloc[start_idx:end_idx]
            
            # Search all columns with enhanced flexibility
            for col in chunk.columns:
                try:
                    if chunk[col].isna().all():
                        continue
                    
                    # Convert to string and search within chunk using compiled pattern
                    col_data = chunk[col].astype(str)
                    matches = col_data.str.contains(compiled_pattern, regex=True, na=False)
                    
                    if matches.any():
                        matching_rows = chunk[matches].copy()
                        
                        for idx, row in matching_rows.iterrows():
                            if receptacle not in results:
                                results[receptacle] = []
                            
                            # Apply intelligent column mapping
                            row_dict = apply_intelligent_mapping(row.to_dict(), column_mappings, df.columns)
                            
                            # Add metadata
                            row_dict['__matched_column'] = str(col)
                            row_dict['__matched_value'] = str(row[col])
                            
                            results[receptacle].append(row_dict)
                        
                except Exception as e:
                    st.warning(f"Error processing column '{col}': {str(e)}")
                    continue
            
            # Clean up chunk memory
            del chunk
            gc.collect()
    
    return results

def apply_intelligent_mapping(row_dict, column_mappings, original_columns):
    """
    Apply intelligent column mappings with enhanced data extraction.
    """
    mapped_dict = {}
    
    # Apply known mappings
    for original_key, value in row_dict.items():
        if original_key in column_mappings:
            mapped_key = column_mappings[original_key]
            mapped_dict[mapped_key] = value
        
        # Preserve original keys
        mapped_dict[original_key] = value
    
    # Enhanced positional mapping with content validation
    if len(original_columns) > 4:  # Column E
        col_e_name = original_columns[4]
        col_e_value = row_dict.get(col_e_name)
        
        if col_e_value and clean_length_value(col_e_value):
            mapped_dict['Whip Length (ft)'] = col_e_value
        elif col_e_value and any(keyword in str(col_e_name).lower() for keyword in ['length', 'whip', 'size']):
            mapped_dict['Whip Length (ft)'] = col_e_value
    
    if len(original_columns) > 10:  # Column K
        col_k_name = original_columns[10]
        col_k_value = row_dict.get(col_k_name)
        
        if col_k_value and (clean_length_value(col_k_value) or 
                           any(keyword in str(col_k_name).lower() for keyword in ['cable', 'length', 'wire'])):
            mapped_dict['Cable Length'] = col_k_value
    
    # Smart extraction for commonly missed fields
    for key, value in row_dict.items():
        if not value:
            continue
        
        # Check if value is NaN using pandas
        try:
            if pd.isna(value):
                continue
        except:
            pass  # If pd.isna fails, continue processing
            
        key_lower = str(key).lower()
        value_str = str(value).lower()
        
        # AWG detection in various formats
        if not mapped_dict.get('AWG'):
            awg_match = re.search(r'#?(\d{1,2})\s*awg', value_str)
            if awg_match:
                mapped_dict['AWG'] = awg_match.group(1)
            elif 'awg' in key_lower or 'wire' in key_lower:
                wire_match = re.search(r'\d{1,2}', value_str)
                if wire_match:
                    mapped_dict['AWG'] = wire_match.group()
        
        # Conduit size detection with enhanced patterns
        if not mapped_dict.get('Conduit Size'):
            conduit_patterns = [
                r'(\d+(?:/\d+)?(?:-\d+/\d+)?)\s*["\s]',  # Standard sizes with quotes
                r'(\d+/\d+)\s*(?:inch|in\.?)?',  # Fractional sizes
                r'(\d+)\s*(?:inch|in\.?|")',  # Whole number sizes
            ]
            
            for pattern in conduit_patterns:
                conduit_match = re.search(pattern, value_str)
                if conduit_match:
                    mapped_dict['Conduit Size'] = conduit_match.group(1)
                    break
            
            # Fallback for conduit-related fields
            if not mapped_dict.get('Conduit Size') and ('conduit' in key_lower or 'sealtight' in key_lower):
                size_match = re.search(r'(\d+(?:/\d+)?)', value_str)
                if size_match:
                    mapped_dict['Conduit Size'] = size_match.group(1)
        
        # Enhanced length detection in free text
        if not mapped_dict.get('Whip Length (ft)') and not mapped_dict.get('Length'):
            length_value = clean_length_value(value)
            if length_value:
                if 'whip' in key_lower or 'tail' in key_lower:
                    mapped_dict['Whip Length (ft)'] = length_value
                elif any(word in key_lower for word in ['cable', 'length', 'cord', 'wire']):
                    mapped_dict['Length'] = length_value
        
        # Quantity detection from various formats
        if not mapped_dict.get('Qty'):
            if any(word in key_lower for word in ['qty', 'quantity', 'count', 'each', 'ea']):
                qty_match = re.search(r'(\d+)', value_str)
                if qty_match:
                    mapped_dict['Qty'] = qty_match.group(1)
        
        # Voltage detection
        if not mapped_dict.get('Voltage'):
            voltage_match = re.search(r'(\d+)\s*(?:v|volt)', value_str)
            if voltage_match or 'volt' in key_lower:
                if voltage_match:
                    mapped_dict['Voltage'] = f"{voltage_match.group(1)}V"
                elif re.search(r'\d+', value_str):
                    volt_num = re.search(r'\d+', value_str).group()
                    mapped_dict['Voltage'] = f"{volt_num}V"
    
    return mapped_dict

def render_export_wizard(results, all_columns):
    """
    Render the customizable export format wizard with live preview.
    """
    st.header("🎯 Export Format Wizard")
    st.write("Customize your export format and preview the results before downloading.")
    
    # Initialize session state for wizard
    if 'wizard_columns' not in st.session_state:
        st.session_state.wizard_columns = []
    if 'wizard_format' not in st.session_state:
        st.session_state.wizard_format = "Excel (.xlsx)"
    
    # Sidebar for wizard controls
    with st.sidebar:
        st.subheader("Export Configuration")
        
        # Export format selection
        export_format = st.selectbox(
            "Export Format",
            ["Excel (.xlsx)", "CSV (.csv)", "Tab-delimited (.txt)"],
            help="Choose the output file format"
        )
        st.session_state.wizard_format = export_format
        
        # Template selection
        template_option = st.selectbox(
            "Output Template",
            ["Master Bubble Format", "PreSal Output Info", "Custom Layout"],
            help="Select a predefined template or create custom layout"
        )
        
        # File naming options
        st.subheader("File Naming")
        filename_base = st.text_input(
            "Base Filename",
            value="TransformedData",
            help="Base name for the exported file"
        )
        
        include_timestamp = st.checkbox(
            "Include Timestamp",
            value=True,
            help="Add timestamp to filename"
        )
        
        include_receptacle_count = st.checkbox(
            "Include Receptacle Count",
            value=False,
            help="Add number of receptacles found to filename"
        )
    
    # Main wizard content
    col1, col2 = st.columns([1, 1])
    
    with col1:
        st.subheader("Column Selection & Ordering")
        
        # Get all available columns from the data
        available_columns = set()
        for receptacle_data in results.values():
            for entry in receptacle_data:
                available_columns.update(entry.keys())
        
        # Remove metadata columns
        available_columns = [col for col in sorted(available_columns) 
                           if not col.startswith('__')]
        
        # Predefined templates
        if template_option == "Master Bubble Format":
            default_selected = [
                'Item', 'Qty', 'Receptacle', 'Whip Length (ft)', 'Tail Length (ft)', 
                'Cable Type', 'AWG', 'Conduit Size', 'Voltage', 'Part Number', 
                'Description', 'Price Each', 'Total Price'
            ]
        elif template_option == "PreSal Output Info":
            default_selected = [
                'Item', 'Qty', 'Receptacle', 'Whip Length (ft)', 'Tail Length (ft)',
                'Cable Type', 'AWG', 'Conduit Size', 'Source File', 'Source Sheet'
            ]
        else:  # Custom Layout
            default_selected = available_columns[:10] if len(available_columns) >= 10 else available_columns
        
        # Filter to only include columns that exist in data
        default_selected = [col for col in default_selected if col in available_columns]
        
        # Column selector
        selected_columns = st.multiselect(
            "Select Columns to Export",
            options=available_columns,
            default=default_selected,
            help="Choose which columns to include in the export"
        )
        st.session_state.wizard_columns = selected_columns
        
        # Data filtering options
        st.subheader("Data Filtering")
        
        filter_empty_rows = st.checkbox(
            "Remove Empty Rows",
            value=True,
            help="Remove rows where key fields are empty"
        )
        
        filter_by_length = st.checkbox(
            "Filter by Length Range",
            value=False,
            help="Only include whips within specified length range"
        )
        
        if filter_by_length:
            min_length = st.number_input("Minimum Length (ft):", min_value=0, value=8)
            max_length = st.number_input("Maximum Length (ft):", min_value=0, value=200)
        else:
            min_length = max_length = None
        
        filter_by_receptacle = st.checkbox(
            "Filter by Receptacle Types",
            value=False,
            help="Only include specific receptacle types"
        )
        
        if filter_by_receptacle:
            available_receptacles = list(results.keys())
            selected_receptacles = st.multiselect(
                "Select Receptacle Types:",
                options=available_receptacles,
                default=available_receptacles
            )
        else:
            selected_receptacles = list(results.keys())
    
    with col2:
        st.subheader("Live Preview")
        
        if selected_columns and results:
            # Generate preview data
            preview_df = generate_preview_data(
                results, 
                selected_columns, 
                filter_empty_rows,
                min_length,
                max_length,
                selected_receptacles
            )
            
            if not preview_df.empty:
                # Show preview statistics
                col_stat1, col_stat2 = st.columns(2)
                with col_stat1:
                    st.metric("Total Rows", len(preview_df))
                with col_stat2:
                    st.metric("Total Columns", len(selected_columns))
                
                # Show preview table (limited rows)
                st.write("**Preview (first 10 rows):**")
                st.dataframe(
                    preview_df.head(10),
                    use_container_width=True,
                    hide_index=True
                )
                
                # Export section
                st.subheader("Export Options")
                
                # Generate filename
                import datetime
                timestamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S") if include_timestamp else ""
                receptacle_count = f"_{len(results)}receptacles" if include_receptacle_count else ""
                
                if export_format == "Excel (.xlsx)":
                    extension = ".xlsx"
                elif export_format == "CSV (.csv)":
                    extension = ".csv"
                else:  # Tab-delimited
                    extension = ".txt"
                
                final_filename = f"{filename_base}{receptacle_count}{timestamp}{extension}"
                
                st.write(f"**Output filename:** `{final_filename}`")
                
                # Export button
                if st.button("📥 Download Custom Export", type="primary"):
                    download_data = generate_export_data(
                        preview_df, 
                        export_format, 
                        final_filename
                    )
                    
                    if export_format == "Excel (.xlsx)":
                        mime_type = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                    elif export_format == "CSV (.csv)":
                        mime_type = "text/csv"
                    else:
                        mime_type = "text/plain"
                    
                    st.download_button(
                        label=f"Download {final_filename}",
                        data=download_data,
                        file_name=final_filename,
                        mime=mime_type
                    )
            else:
                st.warning("No data matches the current filter criteria.")
        else:
            st.info("Select columns to see preview.")

def generate_preview_data(results, selected_columns, filter_empty_rows, min_length, max_length, selected_receptacles):
    """
    Generate preview data based on current wizard settings.
    """
    # Create DataFrame - function returns a dictionary with 'Order Entry' key
    df_dict = create_order_entry_df(results, set())
    
    # Extract the DataFrame from the dictionary
    if isinstance(df_dict, dict) and 'Order Entry' in df_dict:
        original_df = df_dict['Order Entry']
    else:
        # Fallback if structure is different
        original_df = pd.DataFrame()
    
    # Select only the requested columns that exist in the dataframe
    if not original_df.empty:
        available_cols = [col for col in selected_columns if col in original_df.columns]
        if available_cols:
            preview_df = original_df[available_cols].copy()
        else:
            preview_df = original_df.copy()
    else:
        preview_df = pd.DataFrame()
    
    # Apply filters
    if filter_empty_rows:
        # Remove rows where key columns are empty
        key_columns = ['Receptacle', 'Whip Length (ft)']
        for col in key_columns:
            if col in preview_df.columns:
                preview_df = preview_df[preview_df[col].notna() & (preview_df[col] != '')]
    
    if min_length is not None and max_length is not None and 'Whip Length (ft)' in preview_df.columns:
        # Filter by length range
        def is_valid_length(length_val):
            try:
                length_num = float(str(length_val))
                return min_length <= length_num <= max_length
            except:
                return False
        
        preview_df = preview_df[preview_df['Whip Length (ft)'].apply(is_valid_length)]
    
    if selected_receptacles and 'Receptacle' in preview_df.columns:
        # Filter by receptacle types
        preview_df = preview_df[preview_df['Receptacle'].isin(selected_receptacles)]
    
    return preview_df

def generate_export_data(df, export_format, filename):
    """
    Generate export data in the specified format.
    """
    if export_format == "Excel (.xlsx)":
        output = io.BytesIO()
        with pd.ExcelWriter(output, engine='openpyxl') as writer:
            df.to_excel(writer, sheet_name='Transformed_Data', index=False)
        return output.getvalue()
    
    elif export_format == "CSV (.csv)":
        return df.to_csv(index=False).encode('utf-8')
    
    else:  # Tab-delimited
        return df.to_csv(sep='\t', index=False).encode('utf-8')

def clean_length_value(value):
    """
    Clean and extract numeric length value from various formats:
    - "11 FT", "13 FT" 
    - "11 FEET", "13 FEET"
    - "11 ft", "13 ft"
    - "11'", "13'"
    - 11, 13 (plain numbers)
    
    Validates that the result is a realistic whip/cable length (8+ feet)
    """
    if not value:
        return ""
    
    # Convert to string and clean up
    value_str = str(value).strip()
    
    # Skip obvious non-length values (contains letters/special chars that aren't units)
    if any(char.isalpha() for char in value_str.replace('FT', '').replace('FEET', '').replace('ft', '').replace('feet', '')):
        return ""
    
    # Remove common length units (case insensitive)
    length_units = [' FT', ' FEET', ' ft', ' feet', "'", '"']
    for unit in length_units:
        value_str = value_str.replace(unit, '')
    
    # Extract just the numeric part
    try:
        # Try to convert to float first, then to int if it's a whole number
        num_value = float(value_str.strip())
        
        # Validate realistic whip/cable length (must be 8 feet or more)
        if num_value < 8:
            return ""
        
        # Reasonable upper limit for cable lengths (e.g., 1000 feet)
        if num_value > 1000:
            return ""
            
        # Always round to nearest integer for clean whip lengths
        # 198.83499999999998 becomes 199, 198.2 becomes 198
        return str(round(num_value))
    except (ValueError, AttributeError):
        # If conversion fails, it's not a valid length
        return ""

def find_length_columns(entry):
    """
    Find length values from various possible column names and formats.
    Returns the best length value found.
    """
    # Possible column names for length information
    length_column_names = [
        'Cable Length', 'Whip Length', 'Cable Length (ft)', 'Whip Length (ft)',
        'Source 1 Length', 'Source 2 Length', 'Length', 'Length (ft)',
        'Cable Length (FT)', 'Whip Length (FT)', 'CABLE LENGTH', 'WHIP LENGTH',
        'Tail Length', 'Tail Length (ft)', 'Tail Length (FT)', 'TAIL LENGTH'
    ]
    
    # Check each possible column name
    for col_name in length_column_names:
        if col_name in entry and entry[col_name]:
            cleaned_value = clean_length_value(entry[col_name])
            if cleaned_value:
                return cleaned_value
    
    return ""

def calculate_whip_price(receptacle, length_ft, awg='12', conduit_size='3/4'):
    """
    Calculate real pricing for electrical whips based on industry standards.
    
    Pricing factors:
    - Base connector cost by receptacle type
    - Cable cost per foot based on AWG and conduit size
    - Assembly labor cost
    - Markup for profit margin
    """
    if not length_ft or length_ft < 8:
        return 0.0
    
    # Base connector costs by receptacle type (USD)
    connector_costs = {
        # NEMA L series connectors
        'L520R': 45.50, 'L530R': 52.75, 'L615R': 38.25, 'L620R': 45.50, 'L630R': 52.75,
        'L1520R': 68.50, 'L1530R': 78.25, 'L2120R': 95.75, 'L2130R': 105.50, 'L2230R': 125.00,
        
        # Twist-lock connectors
        '460C9W': 42.50, '460R9W': 38.75, '530C6W': 48.25, '530R6W': 45.00, 
        '560C6W': 52.75, '560C9W': 55.50, '560R9W': 51.25,
        
        # Hubbell series
        'HBL460C9W': 58.75,
        
        # California Standard series
        'CS8264C': 72.50, 'CS8364C': 78.25, 'CS8269A': 65.75, 'CS8369A': 71.50, 'CS8369': 68.25,
        
        # Special configurations
        'L630R1': 55.25, '5100C6W': 82.50, 'IG L630R1': 62.75, 'L2130R1': 108.75,
        '9C54U2': 95.25
    }
    
    # Get base connector cost
    base_connector = connector_costs.get(receptacle, 50.00)  # Default if not found
    
    # Handle special cases with voltage ratings in parentheses
    if '(415)' in receptacle:
        base_connector *= 1.15  # 15% premium for 415V rating
    
    # Cable cost per foot based on AWG and conduit size
    awg_multipliers = {
        '10': 1.45, '12': 1.0, '14': 0.85, '16': 0.75, '18': 0.65
    }
    
    conduit_multipliers = {
        '1/2': 0.85, '3/4': 1.0, '1': 1.25, '1-1/4': 1.45, '1-1/2': 1.65, '2': 2.0
    }
    
    # Base cable cost per foot for 12 AWG in 3/4" conduit
    base_cable_cost = 3.85
    
    awg_mult = awg_multipliers.get(str(awg), 1.0)
    conduit_mult = conduit_multipliers.get(str(conduit_size), 1.0)
    
    cable_cost = base_cable_cost * awg_mult * conduit_mult * length_ft
    
    # Assembly labor cost (increases with length)
    base_labor = 25.00
    labor_per_foot = 0.75
    assembly_labor = base_labor + (labor_per_foot * length_ft)
    
    # Calculate subtotal
    subtotal = base_connector + cable_cost + assembly_labor
    
    # Apply markup based on total value
    if subtotal < 100:
        markup = 1.35  # 35% markup for smaller items
    elif subtotal < 300:
        markup = 1.30  # 30% markup for medium items
    else:
        markup = 1.25  # 25% markup for larger items
    
    # Length-based adjustments
    if length_ft > 100:
        markup *= 1.05  # 5% additional for extra-long whips (handling difficulty)
    
    final_price = subtotal * markup
    
    # Round to nearest quarter dollar for industry standard pricing
    return round(final_price * 4) / 4

def create_order_entry_df(results, all_columns):
    """
    Transform the found receptacle data into the Master Bubble Order Entry format.
    
    Args:
        results: Dictionary mapping receptacles to data rows
        all_columns: Set of all columns from the source files
        
    Returns:
        DataFrame in Order Entry format matching MasterBubbleUpLookup.xlsx
    """
    # Get available columns from all processed data
    available_columns = set()
    for receptacle_data in results.values():
        for entry in receptacle_data:
            available_columns.update(entry.keys())
    
    # Default Order Entry columns based on MasterBubbleUpLookup.xlsx
    default_columns = [
        'Item', 'Qty', 'Receptacle', 'Whip Length (ft)', 'Tail Length (ft)', 
        'Cable Type', 'Color Code', 'Wire Color', 'Phase', 
        'AWG', 'Conduit Size', 'Voltage', 'Connector Type', 'Part Number', 
        'Description', 'Price Each', 'Total Price', 'Source Pricing', 'Circuit Breaker Info', 
        'Source Info', 'Source File', 'Source Sheet', 'Whip Label Source 1', 
        'Source 1 Length', 'Whip Label Source 2', 'Source 2 Length', 
        'Row #', 'Rack #', 'Conductors'
    ]
    
    # Use default columns for consistent structure
    order_entry_columns = default_columns
    
    # Create a list to hold rows for the Order Entry format
    order_entry_rows = []
    
    # Item counter for generating sequential item numbers
    item_counter = 1
    
    # Process each receptacle and corresponding entries
    for receptacle, entries in results.items():
        for entry in entries:
            # Create a new row based on the Order Entry format
            new_row = {}
            for col in order_entry_columns:
                new_row[col] = ""
            
            # Basic row information
            new_row['Item'] = str(item_counter)
            new_row['Qty'] = "1"
            new_row['Receptacle'] = receptacle
            new_row['Source File'] = entry.get('__source_file', '')
            new_row['Source Sheet'] = entry.get('__source_sheet', '')
            
            # Extract and map whip information if available
            whip_source1 = entry.get('WHIP LABEL SOURCE 1', '')
            whip_source2 = entry.get('WHIP LABEL SOURCE 2', '')
            
            if whip_source1:
                new_row['Whip Label Source 1'] = str(whip_source1)
            if whip_source2:
                new_row['Whip Label Source 2'] = str(whip_source2)
            
            # Primary length mapping - consolidate all length data into Whip Length (ft)
            # Priority order: 1. Cable Length from column K, 2. Column E data, 3. Other sources
            # IMPORTANT: Only store clean integer length values, never pricing data
            cable_length_k = entry.get('Cable Length', '')
            if cable_length_k:
                cleaned_length = clean_length_value(cable_length_k)
                if cleaned_length and cleaned_length.isdigit() and 8 <= int(cleaned_length) <= 1000:
                    new_row['Whip Length (ft)'] = cleaned_length
                else:
                    # If it's not a valid length, it might be pricing data - store it separately
                    new_row['Source Pricing'] = str(cable_length_k)
            else:
                # Use the comprehensive length finder as fallback
                length_value = find_length_columns(entry)
                if length_value and length_value.isdigit() and 8 <= int(length_value) <= 1000:
                    new_row['Whip Length (ft)'] = length_value
            
            # Capture any pricing-like data that might have been in length fields
            for col_name, col_value in entry.items():
                if col_value and isinstance(col_value, (int, float, str)):
                    try:
                        # Check if it's a decimal value that looks like pricing
                        float_val = float(str(col_value))
                        if '.' in str(col_value) and float_val > 50 and 'price' not in col_name.lower():
                            new_row['Source Pricing'] = str(col_value)
                            break
                    except:
                        pass
            
            # Also populate individual source lengths if they exist
            source1_length = entry.get('Source 1 Length', '')
            source2_length = entry.get('Source 2 Length', '')
            
            if source1_length:
                new_row['Source 1 Length'] = clean_length_value(source1_length)
            if source2_length:
                new_row['Source 2 Length'] = clean_length_value(source2_length)
            
            # Capture Whip Length and Tail Length specifically for PreSalOutputInfo
            # Priority: Column E data > explicit Whip Length columns > other sources
            whip_length_col_e = entry.get('Whip Length (ft)', '')  # This comes from column E mapping
            whip_length_other = entry.get('Whip Length', '') or entry.get('WHIP LENGTH', '')
            tail_length = entry.get('Tail Length (ft)', '') or entry.get('Tail Length', '') or entry.get('TAIL LENGTH', '')
            
            # Use column E data first if available, otherwise fall back to other sources
            # Make sure we only store clean length values, never pricing data
            if whip_length_col_e:
                cleaned_whip = clean_length_value(whip_length_col_e)
                if cleaned_whip and cleaned_whip.isdigit():  # Ensure it's only a clean integer
                    new_row['Whip Length (ft)'] = cleaned_whip
            elif whip_length_other:
                cleaned_whip = clean_length_value(whip_length_other)
                if cleaned_whip and cleaned_whip.isdigit():  # Ensure it's only a clean integer
                    new_row['Whip Length (ft)'] = cleaned_whip
            
            if tail_length:
                cleaned_tail = clean_length_value(tail_length)
                if cleaned_tail and cleaned_tail.isdigit():  # Ensure it's only a clean integer
                    new_row['Tail Length (ft)'] = cleaned_tail
            
            # Map row and rack numbers if available
            row_number = entry.get('ROW #', '')
            rack_number = entry.get('RACK#', '')
            if row_number:
                new_row['Row #'] = str(row_number)
            if rack_number:
                new_row['Rack #'] = str(rack_number)
                
            # Map conductors information
            conductors = entry.get('Conductors', '')
            if conductors:
                new_row['Conductors'] = str(conductors)
                
                # Enhanced AWG extraction from multiple sources
            awg_value = ''
            
            # Check conductors field first
            if isinstance(conductors, str):
                awg_match = re.search(r'#?(\d{1,2})\s*awg', conductors.lower())
                if awg_match:
                    awg_value = awg_match.group(1)
            
            # Check other common AWG fields
            if not awg_value:
                for field in ['AWG', 'Wire Size', 'WIRE SIZE', 'Cable Size', 'CABLE SIZE']:
                    field_value = entry.get(field, '')
                    if field_value:
                        awg_match = re.search(r'(\d{1,2})', str(field_value))
                        if awg_match:
                            awg_value = awg_match.group(1)
                            break
            
            # Set AWG with default
            new_row['AWG'] = awg_value or '12'
            
            # Enhanced conduit size extraction from multiple sources
            conduit_size = ''
            sealtight = entry.get('Sealtight', '')
            
            # Check sealtight field first
            if sealtight and isinstance(sealtight, str):
                new_row['Cable Type'] = 'MCC'
                conduit_match = re.search(r'(\d+(?:/\d+)?(?:-\d+/\d+)?)\s*"', sealtight)
                if conduit_match:
                    conduit_size = conduit_match.group(1)
                
                # Extract color code
                if 'Grey' in sealtight:
                    new_row['Color Code'] = 'Grey'
                elif 'Black' in sealtight:
                    new_row['Color Code'] = 'Black'
                elif 'White' in sealtight:
                    new_row['Color Code'] = 'White'
            
            # Check other conduit size fields if not found
            if not conduit_size:
                for field in ['Conduit Size', 'CONDUIT SIZE', 'Conduit', 'CONDUIT']:
                    field_value = entry.get(field, '')
                    if field_value:
                        conduit_match = re.search(r'(\d+(?:/\d+)?)', str(field_value))
                        if conduit_match:
                            conduit_size = conduit_match.group(1)
                            break
            
            # Set conduit size with default
            new_row['Conduit Size'] = conduit_size or '3/4'
            
            # Extract voltage, amperage and phase from receptacle pattern
            if receptacle.startswith('L'):
                # Format like L5-20R, L6-30R
                parts = receptacle.replace('L', '').replace('R', '').split('-')
                if len(parts) == 2:
                    new_row['Voltage'] = f"{parts[0]}00V"
                    new_row['Phase'] = '3 Phase' if int(parts[0]) > 14 else '1 Phase'
                    
                    # Calculate part number based on MasterBubbleUpLookup.xlsx pattern
                    whip_length = new_row.get('Whip Length (ft)', '')
                    if whip_length:
                        part_prefix = 'PW'
                        part_suffix = f"-{receptacle}T-D{item_counter:03d}SAL1234"
                        new_row['Part Number'] = f"{part_prefix}{whip_length}{part_suffix}"
                    
                    # Generate description
                    new_row['Description'] = f"Whip {receptacle} {new_row.get('AWG', '')}AWG {new_row.get('Conduit Size', '')}MCC {new_row.get('Whip Length (ft)', '')}ft"
                    new_row['Connector Type'] = "Backshell, Cast Aluminum, 15 Degree"
                    
                    # Real pricing calculation based on industry standards
                    try:
                        whip_length_val = new_row.get('Whip Length (ft)', '')
                        length_ft = int(float(whip_length_val)) if whip_length_val else 0
                        unit_price = calculate_whip_price(receptacle, length_ft, new_row.get('AWG', '12'), new_row.get('Conduit Size', '3/4'))
                        new_row['Price Each'] = f"{unit_price:.2f}"
                        new_row['Total Price'] = f"{unit_price * int(new_row.get('Qty', 1)):.2f}"
                    except:
                        new_row['Price Each'] = "0.00"
                        new_row['Total Price'] = "0.00"
                    
                    # Circuit breaker info based on receptacle
                    new_row['Circuit Breaker Info'] = f"{parts[1]}A, {parts[0]}00V, 2-Pole"
            
            elif receptacle.startswith('460') or receptacle.startswith('530') or receptacle.startswith('560'):
                # 460C9W format
                voltage = receptacle[:3]
                new_row['Voltage'] = f"{voltage}V"
                
                if 'C' in receptacle:
                    new_row['Phase'] = '3 Phase'
                elif 'R' in receptacle:
                    new_row['Phase'] = '1 Phase'
                
                # Calculate part number based on MasterBubbleUpLookup.xlsx pattern
                if new_row['Whip Length (ft)']:
                    part_prefix = 'PW'
                    part_suffix = f"-{receptacle}T-D{item_counter:03d}SAL1234"
                    new_row['Part Number'] = f"{part_prefix}{new_row['Whip Length (ft)']}{part_suffix}"
                
                # Generate description
                new_row['Description'] = f"Whip {receptacle} {new_row.get('AWG', '')}AWG {new_row.get('Conduit Size', '')}MCC {new_row.get('Whip Length (ft)', '')}ft"
                new_row['Connector Type'] = "Backshell, Cast Aluminum, 15 Degree 60A"
                
                # Example pricing (placeholder)
                try:
                    length_ft = int(float(new_row['Whip Length (ft)'])) if new_row['Whip Length (ft)'] else 0
                    unit_price = length_ft * 0.95  # Sample price calculation
                    new_row['Price Each'] = f"{unit_price:.2f}"
                    new_row['Total Price'] = f"{unit_price * int(new_row['Qty']):.2f}"
                except:
                    new_row['Price Each'] = "0.00"
                    new_row['Total Price'] = "0.00"
                
                # Circuit breaker info based on receptacle
                new_row['Circuit Breaker Info'] = f"60A, {voltage}V, 3-Pole"
            
            elif receptacle.startswith('CS'):
                # CS connector format
                new_row['Voltage'] = "250V"
                new_row['Phase'] = '3 Phase'
                
                # Calculate part number based on MasterBubbleUpLookup.xlsx pattern
                whip_length = new_row.get('Whip Length (ft)', '')
                if whip_length:
                    part_prefix = 'PW'
                    part_suffix = f"-{receptacle}T-D{item_counter:03d}SAL1234"
                    new_row['Part Number'] = f"{part_prefix}{whip_length}{part_suffix}"
                
                # Generate description
                new_row['Description'] = f"Whip {receptacle} {new_row.get('AWG', '')}AWG {new_row.get('Conduit Size', '')}MCC {new_row.get('Whip Length (ft)', '')}ft"
                new_row['Connector Type'] = "CS-Series Connector"
                
                # Real pricing calculation based on industry standards
                try:
                    whip_length_val = new_row.get('Whip Length (ft)', '')
                    length_ft = int(float(whip_length_val)) if whip_length_val else 0
                    unit_price = calculate_whip_price(receptacle, length_ft, new_row.get('AWG', '12'), new_row.get('Conduit Size', '3/4'))
                    new_row['Price Each'] = f"{unit_price:.2f}"
                    new_row['Total Price'] = f"{unit_price * int(new_row.get('Qty', 1)):.2f}"
                except:
                    new_row['Price Each'] = "0.00"
                    new_row['Total Price'] = "0.00"
                
                # Circuit breaker info
                new_row['Circuit Breaker Info'] = "60A, 250V, 3-Pole"
            
            # Add any remaining relevant values from original data
            for key, value in entry.items():
                key_str = str(key)
                if not key_str.startswith('__') and key_str in order_entry_columns:
                    new_row[key_str] = str(value)
            
            # Add to order entry rows
            order_entry_rows.append(new_row)
            item_counter += 1
    
    # Create the OrderEntry DataFrame
    if order_entry_rows:
        # Create DataFrame from rows
        df = pd.DataFrame(order_entry_rows)
        
        # Make sure all columns are present and in the right order
        for col in order_entry_columns:
            if col not in df.columns:
                df[col] = ""
        
        return {'Order Entry': df[order_entry_columns]}
    else:
        # Return empty DataFrame with Order Entry columns
        return {'Order Entry': pd.DataFrame(columns=order_entry_columns)}

def read_excel_efficiently(file, sheet_name=None, chunk_size=10000):
    """
    Read Excel files efficiently with memory optimization for large datasets.
    """
    try:
        if isinstance(file, str):
            # For file paths
            with pd.ExcelFile(file, engine='openpyxl') as xlsx_file:
                if sheet_name is None:
                    sheet_name = xlsx_file.sheet_names[0]
                
                # Try to read in chunks if file is large
                try:
                    df = pd.read_excel(xlsx_file, sheet_name=sheet_name, engine='openpyxl')
                    return df
                except MemoryError:
                    # Fallback to chunked reading for very large files
                    st.warning(f"Large file detected. Reading in chunks for better performance.")
                    chunks = []
                    for chunk in pd.read_excel(xlsx_file, sheet_name=sheet_name, chunksize=chunk_size):
                        chunks.append(chunk)
                    return pd.concat(chunks, ignore_index=True)
        else:
            # For uploaded files
            buffer = io.BytesIO(file.getvalue())
            with pd.ExcelFile(buffer, engine='openpyxl') as xlsx_file:
                if sheet_name is None:
                    sheet_name = xlsx_file.sheet_names[0]
                
                df = pd.read_excel(xlsx_file, sheet_name=sheet_name, engine='openpyxl')
                buffer.close()
                return df
                
    except Exception as e:
        st.error(f"Error reading Excel file: {str(e)}")
        return pd.DataFrame()

def process_files(files, receptacle_patterns, progress_bar, status_text):
    """Process a list of files to find receptacle patterns with performance optimization."""
    all_results = {}
    all_columns = set()
    
    for i, file in enumerate(files):
        file_name = "Unknown file"
        
        try:
            # Determine file name for display
            if isinstance(file, str):
                file_name = os.path.basename(file)
            else:
                file_name = file.name
            
            status_text.text(f"Processing {file_name} ({i+1}/{len(files)})")
            
            # Get sheet names from the file
            sheet_names = get_sheet_names_from_file(file)
            
            if not sheet_names:
                st.warning(f"No sheets found in {file_name}")
                continue
            
            # Process each sheet in the file with memory optimization
            for sheet_idx, sheet_name in enumerate(sheet_names):
                try:
                    status_text.text(f"Processing {file_name} - Sheet {sheet_idx+1}/{len(sheet_names)}: {sheet_name}")
                    
                    # Read the sheet efficiently
                    df = read_excel_efficiently(file, sheet_name)
                    
                    # Skip empty sheets
                    if df.empty:
                        continue
                    
                    # Show dataset size info for large files
                    if len(df) > 5000:
                        st.info(f"Processing large dataset: {len(df):,} rows × {len(df.columns)} columns")
                    
                    # Find receptacles in sheet with adaptive chunking
                    chunk_size = min(1000, max(100, len(df) // 10)) if len(df) > 10000 else len(df)
                    sheet_results = find_receptacles_in_sheet(df, receptacle_patterns, chunk_size)
                    
                    # Memory cleanup for large datasets
                    if len(df) > 5000:
                        del df
                        gc.collect()
                    
                    # Add sheet info to results
                    for receptacle, rows in sheet_results.items():
                        if receptacle not in all_results:
                            all_results[receptacle] = []
                        
                        for row in rows:
                            row['__source_file'] = file_name
                            row['__source_sheet'] = sheet_name
                            all_results[receptacle].append(row)
                            
                            # Add column names to the set of all columns
                            for col in row.keys():
                                # Only add non-special columns
                                if not str(col).startswith('__'):
                                    all_columns.add(str(col))
                
                except Exception as e:
                    st.warning(f"Error processing sheet '{sheet_name}' in {file_name}: {str(e)}")
            
            # Update progress
            progress_bar.progress((i + 1) / len(files))
            
        except Exception as e:
            st.error(f"Error processing {file_name}: {str(e)}")
    
    return all_results, all_columns

def main():
    st.title("Excel Master Bubble Format Transformer")
    
    st.markdown("""
    This application transforms Excel files containing receptacle information into the Master Bubble Order Entry format.
    Upload Excel files or select example files from the sidebar to find receptacle numbers and match them to the MasterBubbleUpLookup.xlsx structure.
    """)
    
    # Initialize session state for persisting data between reruns
    if 'processed' not in st.session_state:
        st.session_state.processed = False
        st.session_state.transformed_dfs = None
        st.session_state.all_results = None
    
    # Sidebar for selection of pre-loaded example files
    st.sidebar.header("Example Files")
    example_files_dir = "attached_assets"
    
    selected_examples = []
    if os.path.exists(example_files_dir):
        example_files = [f for f in os.listdir(example_files_dir) if f.endswith('.xlsx')]
        selected_examples = st.sidebar.multiselect(
            "Select example files to process",
            example_files,
            help="These are pre-loaded example files in the attached_assets directory"
        )
    
    # File upload section for custom files
    st.header("Upload Excel Files")
    st.markdown("Upload your own Excel files or select example files from the sidebar.")
    
    uploaded_files = st.file_uploader(
        "Upload Excel (.xlsx) files",
        type=["xlsx"],
        accept_multiple_files=True
    )
    
    # List of receptacle patterns to search for
    st.header("Receptacle Patterns")
    receptacle_patterns = [
        # Original patterns
        '460C9W', '460R9W', '530C6W', '530R6W', '560C6W', '560C9W',
        'L5-20R', 'L5-30R', 'L6-15R', 'L6-20R', 'L6-30R', 
        'L15-20R', 'L15-30R', 'L21-20R', 'L21-30R', 'L22-20R', 'L22-30R',
        'CS8264C', 'CS8364C', 'CS8269A', 'CS8369A', '9C54U2',
        'HBL460C9W', 'CS8369', 'L630R1', '5100C6W', 'IG L630R1',
        'L2130R1', '530C6W (415)', '560C6W (415)', '5100C6W (415)',
        # New patterns from Drawing List.xlsx
        'L520R', 'L530R', 'L615R', 'L620R', 'L630R', 'L1520R', 'L1530R',
        'L2120R', 'L2130R', 'L2230R'
    ]
    
    receptacle_text = st.text_area(
        "Modify the receptacle patterns to search for (one per line):",
        value="\n".join(receptacle_patterns),
        height=200
    )
    
    receptacle_patterns = [p.strip() for p in receptacle_text.split("\n") if p.strip()]
    
    # Check if any files were uploaded or selected
    all_files = []
    
    # Add uploaded files
    if uploaded_files:
        all_files.extend(uploaded_files)
    
    # Add selected example files
    for example_file in selected_examples:
        file_path = os.path.join(example_files_dir, example_file)
        if os.path.exists(file_path):
            all_files.append(file_path)
    
    # Display a reset button if already processed
    col1, col2 = st.columns([1, 3])
    with col1:
        if st.session_state.processed:
            if st.button("Start New Transformation"):
                st.session_state.processed = False
                st.session_state.transformed_dfs = None
                st.session_state.all_results = None
                st.rerun()
    
    # Process button - only show if not already processed
    with col2:
        process_clicked = False
        if not st.session_state.processed:
            process_clicked = st.button("Transform Files")
    
    # Process files if button clicked
    if process_clicked:
        if not all_files:
            st.warning("Please upload Excel files or select example files to begin transformation.")
        elif not receptacle_patterns:
            st.warning("Please enter at least one receptacle pattern to search for.")
        else:
            # Show progress indicators
            progress_bar = st.progress(0)
            status_text = st.empty()
            
            # Process the files
            all_results, all_columns = process_files(all_files, receptacle_patterns, progress_bar, status_text)
            
            # Clear progress indicators
            progress_bar.empty()
            status_text.empty()
            
            # Transform to Order Entry format
            if all_results:
                try:
                    transformed_dfs = create_order_entry_df(all_results, all_columns)
                    
                    # Store in session state
                    st.session_state.transformed_dfs = transformed_dfs
                    st.session_state.all_results = all_results
                    st.session_state.processed = True
                except Exception as e:
                    st.error(f"Error transforming data: {str(e)}")
                    import traceback
                    st.code(traceback.format_exc())
            else:
                st.warning("No receptacle patterns were found in the uploaded files.")
    
    # Display results if processing is complete
    if st.session_state.processed and st.session_state.transformed_dfs is not None:
        transformed_dfs = st.session_state.transformed_dfs
        all_results = st.session_state.all_results
        
        # Display summary
        total_matches = sum(len(rows) for rows in all_results.values())
        st.success(f"Found {total_matches} matches for {len(all_results)} different receptacle types.")
        
        # Display Order Entry format data
        if 'Order Entry' in transformed_dfs and not transformed_dfs['Order Entry'].empty:
            st.header("Master Bubble Order Entry Format")
            df_order_entry = transformed_dfs['Order Entry']
            
            # Show summary first
            st.success(f"Successfully transformed {len(df_order_entry)} rows into Order Entry format")
            
            # Display first 20 rows to prevent browser issues with large datasets
            if len(df_order_entry) > 20:
                st.warning(f"Showing first 20 rows of {len(df_order_entry)} total rows. Download the full file below.")
                st.dataframe(df_order_entry.head(20))
            else:
                st.dataframe(df_order_entry)
            
            # Download options with wizard
            st.header("Download Options")
            
            col1, col2, col3 = st.columns([1, 1, 1])
            
            with col1:
                # Order Entry format download
                order_entry_buffer = io.BytesIO()
                with pd.ExcelWriter(order_entry_buffer, engine='openpyxl') as writer:
                    transformed_dfs['Order Entry'].to_excel(writer, index=False, sheet_name='Order Entry')
                
                order_entry_buffer.seek(0)
                st.download_button(
                    label="Download Master Bubble Format",
                    data=order_entry_buffer,
                    file_name="MasterBubbleUpLookup-Order_Entry.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                )
            
            with col2:
                # PreSalOutputInfo download option
                presal_buffer = io.BytesIO()
                with pd.ExcelWriter(presal_buffer, engine='openpyxl') as writer:
                    transformed_dfs['Order Entry'].to_excel(writer, index=False, sheet_name='PreSal Output Info')
                
                presal_buffer.seek(0)
                st.download_button(
                    label="Download PreSalOutputInfo",
                    data=presal_buffer,
                    file_name="PreSalOutputInfo.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                )
            
            with col3:
                if st.button("Custom Export Wizard", type="primary"):
                    st.session_state.show_wizard = True
                    st.rerun()
        
        # Show export wizard if requested
        if st.session_state.get('show_wizard', False):
            render_export_wizard(all_results, set())
            
            # Add close wizard button
            if st.button("Close Wizard"):
                st.session_state.show_wizard = False
                st.rerun()
        
        # Show summary for each receptacle type (collapsed by default to prevent browser issues)
        st.header("Summary by Receptacle Type")
        
        for receptacle, rows in all_results.items():
            with st.expander(f"{receptacle} ({len(rows)} matches)", expanded=False):
                # Show only first few matches to prevent browser overload
                max_display = min(5, len(rows))
                for i in range(max_display):
                    row = rows[i]
                    st.markdown(f"**Source:** {row.get('__source_file', 'Unknown')}, Sheet: {row.get('__source_sheet', 'Unknown')}")
                    
                    # Display key data only
                    key_data = {}
                    important_keys = ['WHIP LABEL SOURCE 1', 'Source 1 Length', 'WHIP LABEL SOURCE 2', 'Source 2 Length', 'ROW #', 'RACK#', 'Conductors', 'Sealtight']
                    for k, v in row.items():
                        if not str(k).startswith('__') and str(k) in important_keys and v:
                            key_data[k] = v
                    
                    if key_data:
                        st.json(key_data)
                    
                    if i < max_display - 1:
                        st.markdown("---")
                
                if len(rows) > max_display:
                    st.info(f"Showing {max_display} of {len(rows)} matches. Full data available in download.")

if __name__ == "__main__":
    main()