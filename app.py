import streamlit as st
import pandas as pd
import io
import os
import re

st.set_page_config(
    page_title="Excel Master Bubble Format Transformer",
    page_icon="📊",
    layout="wide"
)

def get_sheet_names(file):
    """Get all sheet names from an Excel file."""
    try:
        if isinstance(file, str):
            xlsx = pd.ExcelFile(file)
        else:
            # Create a copy of the uploaded file data
            buffer = io.BytesIO(file.getvalue())
            xlsx = pd.ExcelFile(buffer)
        return xlsx.sheet_names
    except Exception as e:
        st.error(f"Error reading Excel file: {str(e)}")
        return []

def find_receptacles_in_sheet(df, receptacle_patterns):
    """
    Find all rows containing receptacle numbers from the given list.
    
    Args:
        df: DataFrame to search in
        receptacle_patterns: List of receptacle patterns to search for
        
    Returns:
        Dictionary mapping receptacles to rows containing them
    """
    results = {}
    
    # Join patterns for regex search
    pattern_str = '|'.join(receptacle_patterns)
    
    # Search each column for receptacle patterns
    for col in df.columns:
        try:
            # Skip columns that are all NaN
            if df[col].isna().all():
                continue
                
            # Convert column to string for regex matching
            col_data = df[col].astype(str)
            
            # Find rows with matches
            matches = col_data.str.contains(pattern_str, regex=True, na=False)
            
            if matches.any():
                matching_rows = df[matches].copy()
                
                # Find specific receptacle that matched
                for receptacle in receptacle_patterns:
                    for idx, row in matching_rows.iterrows():
                        cell_value = str(row[col])
                        if receptacle in cell_value:
                            if receptacle not in results:
                                results[receptacle] = []
                            
                            # Make a copy of the row as a dictionary
                            row_dict = row.to_dict()
                            # Add source column name for reference
                            row_dict['__matched_column'] = str(col)
                            row_dict['__matched_value'] = cell_value
                            
                            results[receptacle].append(row_dict)
        except Exception as e:
            st.warning(f"Error searching column '{col}': {str(e)}")
            continue
    
    return results

def clean_length_value(value):
    """
    Clean and extract numeric length value from various formats:
    - "11 FT", "13 FT" 
    - "11 FEET", "13 FEET"
    - "11 ft", "13 ft"
    - "11'", "13'"
    - 11, 13 (plain numbers)
    """
    if not value:
        return ""
    
    # Convert to string and clean up
    value_str = str(value).strip()
    
    # Remove common length units (case insensitive)
    length_units = [' FT', ' FEET', ' ft', ' feet', "'", '"']
    for unit in length_units:
        value_str = value_str.replace(unit, '')
    
    # Extract just the numeric part
    try:
        # Try to convert to float first, then to int if it's a whole number
        num_value = float(value_str.strip())
        if num_value.is_integer():
            return str(int(num_value))
        else:
            return str(num_value)
    except (ValueError, AttributeError):
        # If conversion fails, return the cleaned string
        return value_str.strip()

def find_length_columns(entry):
    """
    Find length values from various possible column names and formats.
    Returns the best length value found.
    """
    # Possible column names for length information
    length_column_names = [
        'Cable Length', 'Whip Length', 'Cable Length (ft)', 'Whip Length (ft)',
        'Source 1 Length', 'Source 2 Length', 'Length', 'Length (ft)',
        'Cable Length (FT)', 'Whip Length (FT)', 'CABLE LENGTH', 'WHIP LENGTH'
    ]
    
    # Check each possible column name
    for col_name in length_column_names:
        if col_name in entry and entry[col_name]:
            cleaned_value = clean_length_value(entry[col_name])
            if cleaned_value:
                return cleaned_value
    
    return ""

def find_pigtail_length_columns(entry):
    """
    Find pigtail length values from various possible column names and formats.
    Returns the best pigtail length value found.
    """
    # Possible column names for pigtail/tail length information
    pigtail_column_names = [
        'Pigtail Length', 'Tail Length', 'Pigtail Length (ft)', 'Tail Length (ft)',
        'Pigtail Length (FT)', 'Tail Length (FT)', 'PIGTAIL LENGTH', 'TAIL LENGTH',
        'Pig Tail Length', 'PigTail Length'
    ]
    
    # Check each possible column name
    for col_name in pigtail_column_names:
        if col_name in entry and entry[col_name]:
            cleaned_value = clean_length_value(entry[col_name])
            if cleaned_value:
                return cleaned_value
    
    return ""

def find_cable_conduit_type(entry):
    """
    Find cable/conduit type information from Type columns.
    Look for "Metal Clad" or other type specifications.
    """
    # Possible column names for type information including compound headers
    type_column_names = [
        'Type', 'TYPE', 'Cable Type', 'Conduit Type', 'Wire Type',
        'CABLE TYPE', 'CONDUIT TYPE', 'WIRE TYPE',
        'Conduit / Cable', 'CONDUIT / CABLE', 'Conduit/Cable', 'CONDUIT/CABLE',
        'Conduit / Cable >Type', 'Conduit/Cable>Type', 'Conduit/Cable Type',
        'CONDUIT / CABLE >TYPE', 'CONDUIT/CABLE>TYPE', 'CONDUIT/CABLE TYPE',
        'Conduit & Cable Type', 'Cable & Conduit Type', 'Cable/Conduit Type'
    ]
    
    # Check each possible column name
    for col_name in type_column_names:
        if col_name in entry and entry[col_name]:
            type_value = str(entry[col_name]).strip()
            if type_value:
                # Check for Metal Clad (case insensitive) and convert to MCC
                if 'metal clad' in type_value.lower():
                    return 'MCC'
                # Return the type value as-is if it's not empty
                elif type_value.lower() not in ['nan', 'none', '']:
                    return type_value
    
    return ""

def create_order_entry_df(results, all_columns):
    """
    Transform the found receptacle data into the Master Bubble Order Entry format.
    
    Args:
        results: Dictionary mapping receptacles to data rows
        all_columns: Set of all columns from the source files
        
    Returns:
        DataFrame in Order Entry format matching MasterBubbleUpLookup.xlsx
    """
    # Define Order Entry columns based on MasterBubbleUpLookup.xlsx
    order_entry_columns = [
        'Item', 'Qty', 'Receptacle', 'Cable Type', 'Select Cable/Conduit Type', 'Length (ft)', 'Tail Length (ft)', 'Color Code',
        'Wire Color', 'Phase', 'AWG', 'Conduit Size', 'Voltage',
        'Connector Type', 'Part Number', 'Description', 'Price Each',
        'Total Price', 'Circuit Breaker Info', 'Source Info',
        'Source File', 'Source Sheet', 'Whip Label Source 1', 'Source 1 Length',
        'Whip Label Source 2', 'Source 2 Length', 'Row #', 'Rack #', 'Conductors'
    ]
    
    # Create a list to hold rows for the Order Entry format
    order_entry_rows = []
    
    # Item counter for generating sequential item numbers
    item_counter = 1
    
    # Process each receptacle and corresponding entries
    for receptacle, entries in results.items():
        for entry in entries:
            # Extract whip source information
            whip_source1 = entry.get('WHIP LABEL SOURCE 1', '')
            whip_source2 = entry.get('WHIP LABEL SOURCE 2', '')
            source1_length = entry.get('Source 1 Length', '')
            source2_length = entry.get('Source 2 Length', '')
            
            # Create SEPARATE rows for Source 1 and Source 2 (duplicates the row count)
            sources_to_process = []
            
            if whip_source1:
                sources_to_process.append({
                    'whip_label': whip_source1,
                    'length': source1_length,
                    'source_type': 'Source 1'
                })
            
            if whip_source2:
                sources_to_process.append({
                    'whip_label': whip_source2,
                    'length': source2_length,
                    'source_type': 'Source 2'
                })
            
            # If no sources found, create one base row
            if not sources_to_process:
                sources_to_process.append({
                    'whip_label': '',
                    'length': '',
                    'source_type': 'Base'
                })
            
            # Create a separate row for each source
            for source_info in sources_to_process:
                new_row = {}
                for col in order_entry_columns:
                    new_row[col] = ""
                
                # Basic row information
                new_row['Item'] = str(item_counter)
                new_row['Qty'] = "1"
                new_row['Receptacle'] = receptacle
                new_row['Source File'] = entry.get('__source_file', '')
                new_row['Source Sheet'] = entry.get('__source_sheet', '')
                
                # Map the specific source information
                if source_info['whip_label']:
                    new_row['Whip Label'] = str(source_info['whip_label'])
                    new_row['Length (ft)'] = clean_length_value(source_info['length'])
                
                # If no source-specific length, use comprehensive length finder
                if not new_row['Length (ft)']:
                    length_value = find_length_columns(entry)
                    if length_value:
                        new_row['Length (ft)'] = length_value
                
                # Find and map pigtail length to Tail Length (ft)
                pigtail_length = find_pigtail_length_columns(entry)
                if pigtail_length:
                    new_row['Tail Length (ft)'] = pigtail_length
                
                # Find and map cable/conduit type information
                cable_conduit_type = find_cable_conduit_type(entry)
                if cable_conduit_type:
                    new_row['Select Cable/Conduit Type'] = cable_conduit_type
                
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
                
                # Extract AWG information from conductors
                if isinstance(conductors, str):
                    if '#6awg' in conductors:
                        new_row['AWG'] = '6'
                    elif '#8awg' in conductors:
                        new_row['AWG'] = '8'
                    elif '#10awg' in conductors:
                        new_row['AWG'] = '10'
                    elif '#12awg' in conductors:
                        new_row['AWG'] = '12'
            
            # Extract cable type and conduit information
            sealtight = entry.get('Sealtight', '')
            if sealtight:
                new_row['Cable Type'] = 'MCC'
                
                # Extract conduit size
                if isinstance(sealtight, str):
                    if '3/4"' in sealtight:
                        new_row['Conduit Size'] = '3/4'
                    elif '1/2"' in sealtight:
                        new_row['Conduit Size'] = '1/2'
                    elif '1"' in sealtight:
                        new_row['Conduit Size'] = '1'
                    
                    # Extract color code
                    if 'Grey' in sealtight:
                        new_row['Color Code'] = 'Grey'
                    elif 'Black' in sealtight:
                        new_row['Color Code'] = 'Black'
                    elif 'White' in sealtight:
                        new_row['Color Code'] = 'White'
            
            # Extract voltage, amperage and phase from receptacle pattern
            if receptacle.startswith('L'):
                # Format like L5-20R, L6-30R
                parts = receptacle.replace('L', '').replace('R', '').split('-')
                if len(parts) == 2:
                    new_row['Voltage'] = f"{parts[0]}00V"
                    new_row['Phase'] = '3 Phase' if int(parts[0]) > 14 else '1 Phase'
                    
                    # Calculate part number based on MasterBubbleUpLookup.xlsx pattern
                    if new_row['Length (ft)']:
                        part_prefix = 'PW'
                        part_suffix = f"-{receptacle}T-D{item_counter:03d}SAL1234"
                        new_row['Part Number'] = f"{part_prefix}{new_row['Length (ft)']}{part_suffix}"
                    
                    # Generate description
                    new_row['Description'] = f"Whip {receptacle} {new_row.get('AWG', '')}AWG {new_row.get('Conduit Size', '')}MCC {new_row.get('Length (ft)', '')}ft"
                    new_row['Connector Type'] = "Backshell, Cast Aluminum, 15 Degree"
                    
                    # Example pricing (placeholder)
                    try:
                        length_ft = int(float(new_row['Length (ft)'])) if new_row['Length (ft)'] else 0
                        unit_price = length_ft * 0.85  # Sample price calculation
                        new_row['Price Each'] = f"{unit_price:.2f}"
                        new_row['Total Price'] = f"{unit_price * int(new_row['Qty']):.2f}"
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
                if new_row['Length (ft)']:
                    part_prefix = 'PW'
                    part_suffix = f"-{receptacle}T-D{item_counter:03d}SAL1234"
                    new_row['Part Number'] = f"{part_prefix}{new_row['Length (ft)']}{part_suffix}"
                
                # Generate description
                new_row['Description'] = f"Whip {receptacle} {new_row.get('AWG', '')}AWG {new_row.get('Conduit Size', '')}MCC {new_row.get('Length (ft)', '')}ft"
                new_row['Connector Type'] = "Backshell, Cast Aluminum, 15 Degree 60A"
                
                # Example pricing (placeholder)
                try:
                    length_ft = int(float(new_row['Length (ft)'])) if new_row['Length (ft)'] else 0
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
                if new_row['Length (ft)']:
                    part_prefix = 'PW'
                    part_suffix = f"-{receptacle}T-D{item_counter:03d}SAL1234"
                    new_row['Part Number'] = f"{part_prefix}{new_row['Length (ft)']}{part_suffix}"
                
                # Generate description
                new_row['Description'] = f"Whip {receptacle} {new_row.get('AWG', '')}AWG {new_row.get('Conduit Size', '')}MCC {new_row.get('Length (ft)', '')}ft"
                new_row['Connector Type'] = "CS-Series Connector"
                
                # Example pricing (placeholder)
                try:
                    length_ft = int(float(new_row['Length (ft)'])) if new_row['Length (ft)'] else 0
                    unit_price = length_ft * 1.05  # Sample price calculation
                    new_row['Price Each'] = f"{unit_price:.2f}"
                    new_row['Total Price'] = f"{unit_price * int(new_row['Qty']):.2f}"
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

def process_files(files, receptacle_patterns, progress_bar, status_text):
    """Process a list of files to find receptacle patterns."""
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
            sheet_names = get_sheet_names(file)
            
            if not sheet_names:
                st.warning(f"No sheets found in {file_name}")
                continue
            
            # Process each sheet in the file
            for sheet_name in sheet_names:
                try:
                    # Read the sheet
                    if isinstance(file, str):
                        df = pd.read_excel(file, sheet_name=sheet_name)
                    else:
                        df = pd.read_excel(file, sheet_name=sheet_name)
                    
                    # Skip empty sheets
                    if df.empty:
                        continue
                    
                    # Find receptacles in sheet
                    sheet_results = find_receptacles_in_sheet(df, receptacle_patterns)
                    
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
    
    # Initialize persistent receptacle patterns list
    if 'receptacle_patterns' not in st.session_state:
        st.session_state.receptacle_patterns = [
            "460C9W", "460R9W", "530C6W", "530R6W", "550C6W", "550R6W", 
            "660C6W", "660R6W", "L5-20R", "L6-20R", "L6-30R", "L14-20R", 
            "L14-30R", "L15-20R", "L15-30R", "L21-20R", "L21-30R", "CS8164C", 
            "CS8264C", "CS8364C", "CS8464C", "SS1-50R", "SS2-50R", "SS3-50R", 
            "SS4-50R", "6-20R", "6-30R", "6-50R", "10-20R", "10-30R", "10-50R", 
            "14-20R", "14-30R", "14-50R", "15-20R", "15-30R", "15-50R"
        ]
    
    # Sidebar for selection of pre-loaded example files
    st.sidebar.header("Example Files")
    example_files_dir = "attached_assets"
    
    selected_examples = []
    if os.path.exists(example_files_dir):
        example_files = [f for f in os.listdir(example_files_dir) if f.endswith('.xlsx')]
        
        # File selection
        selected_examples = st.sidebar.multiselect(
            "Select example files to process",
            example_files,
            help="These are pre-loaded example files in the attached_assets directory"
        )
        
        # File deletion section
        if example_files:
            st.sidebar.subheader("Manage Files")
            st.sidebar.write("Delete unwanted files:")
            
            for file in example_files:
                col1, col2 = st.sidebar.columns([3, 1])
                with col1:
                    st.write(f"📄 {file}")
                with col2:
                    if st.button("🗑️", key=f"delete_{file}", help=f"Delete {file}"):
                        try:
                            file_path = os.path.join(example_files_dir, file)
                            os.remove(file_path)
                            st.success(f"Deleted {file}")
                            st.rerun()
                        except Exception as e:
                            st.error(f"Error deleting {file}: {str(e)}")
    
    # File upload section for custom files
    st.header("Upload Excel Files")
    st.markdown("Upload your own Excel files or select example files from the sidebar.")
    
    uploaded_files = st.file_uploader(
        "Upload Excel (.xlsx) files",
        type=["xlsx"],
        accept_multiple_files=True
    )
    
    # Receptacle patterns management with persistent append functionality
    st.header("Receptacle Patterns")
    
    # Display current patterns
    st.write(f"**Current patterns ({len(st.session_state.receptacle_patterns)}):**")
    st.write(", ".join(st.session_state.receptacle_patterns))
    
    # Input for new patterns to add
    new_patterns = st.text_area(
        "Add new receptacle patterns (one per line):",
        value="",
        height=100,
        help="Enter new patterns to ADD to your existing list. These will be permanently added to your pattern list."
    )
    
    col1, col2, col3 = st.columns(3)
    
    with col1:
        if st.button("Add New Patterns"):
            if new_patterns.strip():
                new_pattern_list = [p.strip() for p in new_patterns.split('\n') if p.strip()]
                added_count = 0
                for pattern in new_pattern_list:
                    if pattern not in st.session_state.receptacle_patterns:
                        st.session_state.receptacle_patterns.append(pattern)
                        added_count += 1
                st.success(f"Added {added_count} new patterns!")
                st.rerun()
    
    with col2:
        if st.button("Reset to Default"):
            st.session_state.receptacle_patterns = [
                '460C9W', '460R9W', '530C6W', '530R6W', '560C6W', '560C9W',
                'L5-20R', 'L5-30R', 'L6-15R', 'L6-20R', 'L6-30R', 
                'L15-20R', 'L15-30R', 'L21-20R', 'L21-30R', 'L22-20R', 'L22-30R',
                'CS8264C', 'CS8364C', 'CS8269A', 'CS8369A', '9C54U2'
            ]
            st.success("Reset to default patterns!")
            st.rerun()
    
    with col3:
        if st.button("Clear All Patterns"):
            st.session_state.receptacle_patterns = []
            st.success("Cleared all patterns!")
            st.rerun()
    
    # Use the persistent patterns
    receptacle_patterns = st.session_state.receptacle_patterns
    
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
            
            # Create download options
            st.header("Download Options")
            
            # Order Entry format download
            order_entry_buffer = io.BytesIO()
            with pd.ExcelWriter(order_entry_buffer, engine='openpyxl') as writer:
                transformed_dfs['Order Entry'].to_excel(writer, index=False, sheet_name='Order Entry')
            
            order_entry_buffer.seek(0)
            st.download_button(
                label="Download Master Bubble Order Entry Format",
                data=order_entry_buffer,
                file_name="MasterBubbleUpLookup-Order_Entry.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )
            
            # PreSalOutputInfo download option
            presal_buffer = io.BytesIO()
            with pd.ExcelWriter(presal_buffer, engine='openpyxl') as writer:
                transformed_dfs['Order Entry'].to_excel(writer, index=False, sheet_name='PreSal Output Info')
            
            presal_buffer.seek(0)
            st.download_button(
                label="Download as PreSalOutputInfo",
                data=presal_buffer,
                file_name="PreSalOutputInfo.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )
        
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