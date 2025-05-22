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

# List of receptacle patterns to search for
RECEPTACLE_PATTERNS = [
    '460C9W', '460R9W', '530C6W', '530R6W', '560C6W', '560C9W',
    'L5-20R', 'L5-30R', 'L6-15R', 'L6-20R', 'L6-30R', 
    'L15-20R', 'L15-30R', 'L21-20R', 'L21-30R', 'L22-20R', 'L22-30R',
    'CS8264C', 'CS8364C', 'CS8269A', 'CS8369A', '9C54U2'
]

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

def get_category_column_mappings():
    """
    Return predefined column mappings for different categories based on
    MasterBubbleUpLookup.xlsx structure.
    """
    # Order Entry columns (standard bubbleup format)
    order_entry_columns = [
        'Receptacle', 'Description', 'Voltage', 'Amperage', 'Phase',
        'Manufacturer', 'Material', 'Part Number', 'Catalog Number',
        'Source File', 'Source Sheet', 'Source Column', 'Matched Value',
        'Comments'
    ]
    
    # BOM Equipment columns
    bom_eq_columns = [
        'Receptacle', 'Equipment ID', 'Type', 'Voltage', 'Amperage', 'Phase',
        'Quantity', 'Manufacturer', 'Part Number', 'Catalog Number',
        'Source File', 'Source Sheet', 'Source Column', 'Matched Value',
        'Comments'
    ]
    
    # Drawing Detail columns
    drawing_detail_columns = [
        'Receptacle', 'Drawing Number', 'Detail ID', 'Location', 
        'Installation Type', 'Voltage', 'Amperage', 'Phase',
        'Source File', 'Source Sheet', 'Source Column', 'Matched Value',
        'Comments'
    ]
    
    # Define additional categories and their columns here
    return {
        'Order Entry': order_entry_columns,
        'BOM_Eq': bom_eq_columns,
        'Drawing Details': drawing_detail_columns
    }

def categorize_receptacle(receptacle):
    """
    Determine the appropriate category for a receptacle based on its pattern.
    """
    # This is a simple categorization - in a real app you might have more complex logic
    # based on the actual MasterBubbleUpLookup.xlsx structure
    if receptacle.startswith('L'):
        return 'Order Entry'  # L5-20R etc. might be a good fit for Order Entry
    elif receptacle.startswith('CS'):
        return 'BOM_Eq'       # CS connectors might be equipment related
    else:
        return 'Drawing Details'  # Default to drawing details for others

def transform_to_master_bubble(results, all_columns):
    """
    Transform the found receptacle data into multiple Master Bubble formats
    based on different categories.
    
    Args:
        results: Dictionary mapping receptacles to data rows
        all_columns: Set of all columns from the source files
        
    Returns:
        Dictionary of DataFrames for different categories (Order Entry, BOM_Eq, etc.)
    """
    # Get category column mappings
    category_mappings = get_category_column_mappings()
    
    # Create a dictionary to hold rows for each category
    categorized_rows = {category: [] for category in category_mappings.keys()}
    
    # Process each receptacle and corresponding entries
    for receptacle, entries in results.items():
        # Determine the best category for this receptacle
        category = categorize_receptacle(receptacle)
        
        for entry in entries:
            # Create a new row based on the appropriate column format
            columns = category_mappings[category]
            new_row = {col: '' for col in columns}
            
            # Fill in basic information
            new_row['Receptacle'] = receptacle
            new_row['Source File'] = entry.get('__source_file', '')
            new_row['Source Sheet'] = entry.get('__source_sheet', '')
            new_row['Source Column'] = entry.get('__matched_column', '')
            new_row['Matched Value'] = entry.get('__matched_value', '')
            
            # Extract voltage, amperage from receptacle code if possible
            if receptacle.startswith('L'):
                # Format like L5-20R, L6-30R
                parts = receptacle.replace('L', '').replace('R', '').split('-')
                if len(parts) == 2:
                    new_row['Voltage'] = f"{parts[0]}00V"
                    new_row['Amperage'] = parts[1]
                    if int(parts[0]) > 14:
                        new_row['Phase'] = '3 Phase'
                    else:
                        new_row['Phase'] = '1 Phase'
                        
                    # Order Entry specific fields
                    if category == 'Order Entry':
                        new_row['Description'] = f"L-Series {parts[0]}00V {parts[1]}A Receptacle"
                        new_row['Manufacturer'] = 'Standard'
                    
                    # BOM_Eq specific fields
                    elif category == 'BOM_Eq':
                        new_row['Equipment ID'] = f"L{parts[0]}-{parts[1]}"
                        new_row['Type'] = 'Receptacle'
                        new_row['Quantity'] = '1'
                    
                    # Drawing Details specific fields
                    elif category == 'Drawing Details':
                        new_row['Drawing Number'] = f"DR-L{parts[0]}{parts[1]}"
                        new_row['Detail ID'] = f"L-{parts[0]}{parts[1]}"
                        new_row['Location'] = 'TBD'
                        new_row['Installation Type'] = 'Surface Mount'
            
            elif receptacle.startswith('460') or receptacle.startswith('530') or receptacle.startswith('560'):
                # 460C9W format
                voltage = receptacle[:3]
                amperage = receptacle[-2:-1]
                new_row['Voltage'] = f"{voltage}V"
                new_row['Amperage'] = amperage
                new_row['Phase'] = '3 Phase'
                
                # Category-specific fields
                if category == 'Order Entry':
                    new_row['Description'] = f"{voltage}V {amperage}A Receptacle"
                elif category == 'BOM_Eq':
                    new_row['Equipment ID'] = f"{voltage}-{amperage}"
                    new_row['Type'] = 'Power Receptacle'
                    new_row['Quantity'] = '1'
                elif category == 'Drawing Details':
                    new_row['Drawing Number'] = f"DR-{voltage}{amperage}"
                    new_row['Detail ID'] = f"{voltage}-{amperage}"
                    new_row['Location'] = 'TBD'
            
            elif receptacle.startswith('CS'):
                # CS8264C format
                new_row['Voltage'] = "250V"
                new_row['Phase'] = '3 Phase'
                
                # CS connector specific fields
                if category == 'Order Entry':
                    new_row['Description'] = f"CS-Series {receptacle} Connector"
                    new_row['Manufacturer'] = 'Specialty'
                elif category == 'BOM_Eq':
                    new_row['Equipment ID'] = receptacle
                    new_row['Type'] = 'Specialty Connector'
                    new_row['Quantity'] = '1'
                elif category == 'Drawing Details':
                    new_row['Drawing Number'] = f"DR-{receptacle}"
                    new_row['Detail ID'] = receptacle
                    new_row['Location'] = 'TBD'
                    new_row['Installation Type'] = 'Special Mount'
            
            # Add values from original data row to corresponding columns
            for key, value in entry.items():
                key_str = str(key)
                if not key_str.startswith('__') and key_str in columns:
                    new_row[key_str] = value
            
            # Add to the appropriate category
            categorized_rows[category].append(new_row)
    
    # Create DataFrames for each category
    transformed_dfs = {}
    for category, rows in categorized_rows.items():
        if rows:
            # Create DataFrame and convert all values to strings to avoid mixed type issues
            df = pd.DataFrame(rows)
            for col in df.columns:
                if col not in ['Source File', 'Source Sheet', 'Source Column']:
                    df[col] = df[col].astype(str)
            transformed_dfs[category] = df
        else:
            # Create empty DataFrame with the appropriate columns
            transformed_dfs[category] = pd.DataFrame(columns=category_mappings[category])
    
    return transformed_dfs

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
    This application transforms Excel files containing receptacle information into the standardized Master Bubble Format.
    Upload Excel files or select example files from the sidebar to find receptacle numbers and reformat them.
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
    st.markdown("Upload your own Excel files or use the example files from the sidebar.")
    
    uploaded_files = st.file_uploader(
        "Upload Excel (.xlsx) files",
        type=["xlsx"],
        accept_multiple_files=True
    )
    
    # List of receptacle patterns to search for
    st.header("Receptacle Patterns")
    receptacle_text = st.text_area(
        "Modify the receptacle patterns to search for (one per line):",
        value="\n".join(RECEPTACLE_PATTERNS),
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
            
            # Transform to Master Bubble Format with categories
            if all_results:
                transformed_dfs = transform_to_master_bubble(all_results, all_columns)
                
                # Store in session state
                st.session_state.transformed_dfs = transformed_dfs
                st.session_state.all_results = all_results
                st.session_state.processed = True
                
                # No rerun needed - continue to display the results
            else:
                st.warning("No receptacle patterns were found in the uploaded files.")
    
    # Display results if processing is complete (either from this run or previous)
    if st.session_state.processed and st.session_state.transformed_dfs is not None:
        transformed_dfs = st.session_state.transformed_dfs
        all_results = st.session_state.all_results
        
        # Display summary
        total_matches = sum(len(rows) for rows in all_results.values())
        st.success(f"Found {total_matches} matches for {len(all_results)} different receptacle types.")
        
        # Create tabs for each category
        categories = list(transformed_dfs.keys())
        if categories:
            tabs = st.tabs(categories)
            
            for i, category in enumerate(categories):
                with tabs[i]:
                    st.subheader(f"{category} Format")
                    df = transformed_dfs[category]
                    
                    # Display the dataframe
                    st.dataframe(df)
                    
                    # Create download button for this category
                    if not df.empty:
                        buffer = io.BytesIO()
                        with pd.ExcelWriter(buffer, engine='openpyxl') as writer:
                            df.to_excel(writer, index=False, sheet_name=category)
                        
                        buffer.seek(0)
                        
                        st.download_button(
                            label=f"Download {category} Format",
                            data=buffer,
                            file_name=f"MasterBubbleUp-{category.replace(' ', '_')}.xlsx",
                            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                        )
        
        # Provide combined download options
        st.header("Combined Download Options")
        
        # Create BytesIO objects for combined downloads
        combined_buffer = io.BytesIO()
        presal_buffer = io.BytesIO()
        
        # Write all categories to a single Excel file with multiple sheets
        with pd.ExcelWriter(combined_buffer, engine='openpyxl') as writer:
            for category, df in transformed_dfs.items():
                if not df.empty:
                    df.to_excel(writer, index=False, sheet_name=category)
        
        # Create the PreSalOutputInfo file with all data combined
        all_data = []
        for category, df in transformed_dfs.items():
            if not df.empty:
                # Add category column
                df_copy = df.copy()
                df_copy['Category'] = category
                all_data.append(df_copy)
        
        if all_data:
            combined_df = pd.concat(all_data, ignore_index=True)
            with pd.ExcelWriter(presal_buffer, engine='openpyxl') as writer:
                combined_df.to_excel(writer, index=False, sheet_name='PreSal Output Info')
        
        # Reset buffer positions
        combined_buffer.seek(0)
        presal_buffer.seek(0)
        
        # Create download buttons side by side
        col1, col2 = st.columns(2)
        
        with col1:
            st.download_button(
                label="Download All Categories (Multiple Sheets)",
                data=combined_buffer,
                file_name="MasterBubbleUp-All_Categories.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )
        
        with col2:
            st.download_button(
                label="Download PreSalOutputInfo",
                data=presal_buffer,
                file_name="PreSalOutputInfo.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )
        
        # Show details for each receptacle
        st.header("Detailed Results by Receptacle Type")
        
        for receptacle, rows in all_results.items():
            with st.expander(f"{receptacle} ({len(rows)} matches)"):
                for i, row in enumerate(rows):
                    st.markdown(f"**Source:** {row.get('__source_file', 'Unknown')}, Sheet: {row.get('__source_sheet', 'Unknown')}")
                    
                    # Show matched value
                    matched_col = row.get('__matched_column', 'Unknown column')
                    matched_val = row.get('__matched_value', 'Unknown value')
                    st.markdown(f"**Match found in column '{matched_col}':** {matched_val}")
                    
                    # Display all data from the row (excluding special fields)
                    display_data = {}
                    for k, v in row.items():
                        if not str(k).startswith('__'):
                            display_data[k] = v
                    
                    if display_data:
                        st.dataframe(pd.DataFrame([display_data]))
                    
                    if i < len(rows) - 1:
                        st.markdown("---")

if __name__ == "__main__":
    main()