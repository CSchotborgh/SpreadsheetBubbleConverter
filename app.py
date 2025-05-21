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
                            row_dict['__matched_column'] = col
                            row_dict['__matched_value'] = cell_value
                            
                            results[receptacle].append(row_dict)
        except Exception as e:
            st.warning(f"Error searching column '{col}': {str(e)}")
            continue
    
    return results

def transform_to_master_bubble(results, all_columns):
    """
    Transform the found receptacle data into Master Bubble format.
    
    Args:
        results: Dictionary mapping receptacles to data rows
        all_columns: Set of all columns from the source files
        
    Returns:
        DataFrame in Master Bubble format
    """
    # Create Master Bubble Format columns
    bubble_columns = [
        'Receptacle', 'Description', 'Voltage', 'Amperage', 'Phase',
        'Source File', 'Source Sheet', 'Source Column', 'Matched Value'
    ]
    
    # Add all unique columns from source files as additional information
    additional_columns = []
    for col in all_columns:
        col_str = str(col)
        if col_str not in bubble_columns and not col_str.startswith('__'):
            additional_columns.append(col_str)
    
    # Add sorted additional columns
    for col in sorted(additional_columns):
        bubble_columns.append(col)
    
    # Create rows for transformed data
    transformed_rows = []
    
    for receptacle, entries in results.items():
        for entry in entries:
            # Create a new row in Master Bubble format
            new_row = {}
            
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
            elif receptacle.startswith('460') or receptacle.startswith('530') or receptacle.startswith('560'):
                # 460C9W format
                voltage = receptacle[:3]
                amperage = receptacle[-2:-1]
                new_row['Voltage'] = f"{voltage}V"
                new_row['Amperage'] = amperage
                new_row['Phase'] = '3 Phase'
            elif receptacle.startswith('CS'):
                # CS8264C format
                new_row['Voltage'] = "250V"
                new_row['Phase'] = '3 Phase'
            
            # Initialize remaining bubble columns
            for col in bubble_columns:
                if col not in new_row:
                    new_row[col] = ''
            
            # Add values from original data row to corresponding columns
            for key, value in entry.items():
                key_str = str(key)
                if not key_str.startswith('__') and key_str in bubble_columns:
                    new_row[key_str] = value
            
            transformed_rows.append(new_row)
    
    # Create DataFrame from the transformed rows
    if transformed_rows:
        return pd.DataFrame(transformed_rows)
    else:
        # Create empty DataFrame with bubble columns
        return pd.DataFrame(columns=bubble_columns)

def main():
    st.title("Excel Master Bubble Format Transformer")
    
    st.markdown("""
    This application transforms Excel files containing receptacle information into the standardized Master Bubble Format.
    Upload Excel files or select example files from the sidebar to find receptacle numbers and reformat them.
    """)
    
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
    
    # Process button
    if st.button("Transform Files"):
        if not all_files:
            st.warning("Please upload Excel files or select example files to begin transformation.")
            return
            
        if not receptacle_patterns:
            st.warning("Please enter at least one receptacle pattern to search for.")
            return
        
        # Show progress
        progress_bar = st.progress(0)
        status_text = st.empty()
        
        # Collect results from all files
        all_results = {}
        all_columns = set()
        
        # Process each file
        for i, file in enumerate(all_files):
            file_name = "Unknown file"
            
            try:
                # Determine file name for display
                if isinstance(file, str):
                    file_name = os.path.basename(file)
                else:
                    file_name = file.name
                
                status_text.text(f"Processing {file_name} ({i+1}/{len(all_files)})")
                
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
                progress_bar.progress((i + 1) / len(all_files))
                
            except Exception as e:
                st.error(f"Error processing {file_name}: {str(e)}")
        
        # Clear progress
        progress_bar.empty()
        status_text.empty()
        
        # Report results
        if all_results:
            total_matches = sum(len(rows) for rows in all_results.values())
            st.success(f"Found {total_matches} matches for {len(all_results)} different receptacle types.")
            
            # Create the transformed data in Master Bubble Format
            transformed_df = transform_to_master_bubble(all_results, all_columns)
            
            # Display the transformed data
            st.header("Transformed Data (Master Bubble Format)")
            st.dataframe(transformed_df)
            
            # Save and provide download buttons for the transformed data
            if not transformed_df.empty:
                # Create BytesIO objects for both download options
                master_buffer = io.BytesIO()
                presal_buffer = io.BytesIO()
                
                # Clean the DataFrame: convert all columns to string type
                # to avoid mixed type errors during export
                clean_df = transformed_df.copy()
                for col in clean_df.columns:
                    if col not in ['Source File', 'Source Sheet', 'Source Column']:
                        clean_df[col] = clean_df[col].astype(str)
                
                # Write to the master buffer
                with pd.ExcelWriter(master_buffer, engine='openpyxl') as writer:
                    clean_df.to_excel(writer, index=False, sheet_name='Master Bubble Format')
                
                # Write to the PreSalOutputInfo buffer
                with pd.ExcelWriter(presal_buffer, engine='openpyxl') as writer:
                    clean_df.to_excel(writer, index=False, sheet_name='PreSal Output Info')
                
                # Reset buffer positions
                master_buffer.seek(0)
                presal_buffer.seek(0)
                
                # Create download buttons side by side
                col1, col2 = st.columns(2)
                
                with col1:
                    st.download_button(
                        label="Download Master Bubble Format",
                        data=master_buffer,
                        file_name="master_bubble_format.xlsx",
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
                        
                        st.dataframe(pd.DataFrame([display_data]))
                        
                        if i < len(rows) - 1:
                            st.markdown("---")
        else:
            st.warning("No receptacle patterns were found in the uploaded files.")

if __name__ == "__main__":
    main()