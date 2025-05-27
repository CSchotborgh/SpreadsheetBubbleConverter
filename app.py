import streamlit as st
import pandas as pd
import io
from pathlib import Path
import re

# Configure page
st.set_page_config(
    page_title="Excel Receptacle Processor",
    page_icon="⚡",
    layout="wide"
)

st.title("⚡ Excel Receptacle Processor")
st.markdown("Process Excel files to find receptacle patterns and transform them into Order Entry format.")

def get_sheet_names(file):
    """Get all sheet names from an Excel file."""
    try:
        excel_file = pd.ExcelFile(file)
        return excel_file.sheet_names
    except Exception as e:
        st.error(f"Error reading Excel file: {e}")
        return []

def find_receptacles_in_sheet(df, receptacle_patterns):
    """Find all rows containing receptacle numbers from the given list."""
    results = {}
    
    for pattern in receptacle_patterns:
        pattern_results = []
        
        # Search through all columns and rows
        for idx, row in df.iterrows():
            for col in df.columns:
                cell_value = str(row[col]).strip().upper()
                if pattern.upper() in cell_value:
                    # Found a match, store the entire row with metadata
                    row_data = row.to_dict()
                    row_data['_source_row'] = idx
                    row_data['_source_column'] = col
                    row_data['_matched_pattern'] = pattern
                    pattern_results.append(row_data)
                    break  # Only count each row once per pattern
        
        if pattern_results:
            results[pattern] = pattern_results
    
    return results

def clean_length_value(value):
    """Clean and extract numeric length value from various formats."""
    if pd.isna(value) or value == "":
        return ""
    
    value_str = str(value).strip().upper()
    
    # Remove common suffixes and extract number
    patterns = [
        r'(\d+\.?\d*)\s*(?:FT|FEET|\')',  # "11 FT", "13 FEET", "11'"
        r'(\d+\.?\d*)',  # Plain numbers
    ]
    
    for pattern in patterns:
        match = re.search(pattern, value_str)
        if match:
            return match.group(1)
    
    return ""

def find_length_columns(entry):
    """Find length values from various possible column names and formats."""
    length_keywords = ['LENGTH', 'LEN', 'CORD LENGTH', 'CABLE LENGTH', 'WHIP LENGTH']
    
    for col, value in entry.items():
        col_upper = str(col).upper()
        for keyword in length_keywords:
            if keyword in col_upper:
                cleaned = clean_length_value(value)
                if cleaned:
                    return cleaned
    return ""

def find_pigtail_length_columns(entry):
    """Find pigtail length values from various possible column names and formats."""
    pigtail_keywords = ['PIGTAIL', 'TAIL', 'PIG TAIL', 'PIGTAIL LENGTH', 'TAIL LENGTH']
    
    for col, value in entry.items():
        col_upper = str(col).upper()
        for keyword in pigtail_keywords:
            if keyword in col_upper:
                cleaned = clean_length_value(value)
                if cleaned:
                    return cleaned
    return "10"  # Default value when no pigtail length found

def find_cable_conduit_type(entry):
    """Find cable/conduit type information from Type columns."""
    type_keywords = ['TYPE', 'CABLE TYPE', 'CONDUIT TYPE', 'WIRE TYPE']
    
    for col, value in entry.items():
        col_upper = str(col).upper()
        for keyword in type_keywords:
            if keyword in col_upper and pd.notna(value):
                value_str = str(value).strip()
                if "METAL" in value_str.upper() or "MC" in value_str.upper():
                    return "Metal Clad"
                elif value_str:
                    return value_str
    return ""

def create_order_entry_df(results, all_columns):
    """Transform the found receptacle data into the Master Bubble Order Entry format."""
    
    # Define the exact Order Entry format headers
    order_entry_headers = [
        "Item", "Part Number", "Description", "Qty", "Length (ft)", 
        "Tail Length (ft)", "AWG", "Conduit Size", "Voltage", "Phase", 
        "Connector Type", "Price Each", "Total Price", "Circuit Breaker Info"
    ]
    
    order_entry_rows = []
    item_counter = 1
    
    for receptacle, entries in results.items():
        for entry in entries:
            # Create new row with all required columns
            new_row = {header: "" for header in order_entry_headers}
            
            # Fill in the basic information
            new_row['Item'] = item_counter
            new_row['Qty'] = "1"  # Default quantity
            
            # Extract length information
            length = find_length_columns(entry)
            new_row['Length (ft)'] = length if length else "10"  # Default length
            
            # Extract pigtail length information
            tail_length = find_pigtail_length_columns(entry)
            new_row['Tail Length (ft)'] = tail_length
            
            # Extract other information from the source data
            for col, value in entry.items():
                col_upper = str(col).upper()
                
                # AWG extraction
                if 'AWG' in col_upper and pd.notna(value):
                    new_row['AWG'] = str(value).strip()
                
                # Conduit size extraction
                elif any(keyword in col_upper for keyword in ['CONDUIT', 'SIZE']) and pd.notna(value):
                    new_row['Conduit Size'] = str(value).strip()
                
                # Voltage extraction
                elif 'VOLTAGE' in col_upper or 'VOLT' in col_upper and pd.notna(value):
                    new_row['Voltage'] = str(value).strip()
            
            # Set default values based on receptacle type
            if receptacle.startswith('L'):
                # NEMA twist-lock receptacles
                new_row['Voltage'] = "250V"
                new_row['Phase'] = '3 Phase'
            elif receptacle.startswith('460'):
                # 460V receptacles
                new_row['Voltage'] = "460V"
                new_row['Phase'] = '3 Phase'
            elif receptacle.startswith('CS'):
                # CS connector format
                new_row['Voltage'] = "250V"
                new_row['Phase'] = '3 Phase'
            
            # Calculate part number
            if new_row['Length (ft)']:
                part_prefix = 'PW'
                part_suffix = f"-{receptacle}T-D{item_counter:03d}SAL1234"
                new_row['Part Number'] = f"{part_prefix}{new_row['Length (ft)']}{part_suffix}"
            
            # Generate description
            new_row['Description'] = f"Whip {receptacle} {new_row.get('AWG', '')}AWG {new_row.get('Conduit Size', '')}MCC {new_row.get('Length (ft)', '')}ft"
            new_row['Connector Type'] = "Backshell, Cast Aluminum, 15 Degree 60A"
            
            # Example pricing
            try:
                length_ft = int(float(new_row['Length (ft)'])) if new_row['Length (ft)'] else 0
                unit_price = length_ft * 0.95
                new_row['Price Each'] = f"{unit_price:.2f}"
                new_row['Total Price'] = f"{unit_price * int(new_row['Qty']):.2f}"
            except:
                new_row['Price Each'] = "0.00"
                new_row['Total Price'] = "0.00"
            
            # Circuit breaker info
            new_row['Circuit Breaker Info'] = f"60A, 250V, 3-Pole"
            
            order_entry_rows.append(new_row)
            item_counter += 1
    
    return pd.DataFrame(order_entry_rows)

def process_files(files, receptacle_patterns, progress_bar, status_text):
    """Process a list of files to find receptacle patterns."""
    all_results = {}
    all_columns = set()
    
    for i, file in enumerate(files):
        status_text.text(f"Processing {file.name}...")
        progress_bar.progress((i + 1) / len(files))
        
        try:
            # Get all sheet names
            sheet_names = get_sheet_names(file)
            
            file_results = {}
            
            for sheet_name in sheet_names:
                try:
                    # Read the sheet
                    df = pd.read_excel(file, sheet_name=sheet_name)
                    all_columns.update(df.columns.tolist())
                    
                    # Find receptacles in this sheet
                    sheet_results = find_receptacles_in_sheet(df, receptacle_patterns)
                    
                    # Merge results
                    for receptacle, entries in sheet_results.items():
                        if receptacle not in file_results:
                            file_results[receptacle] = []
                        file_results[receptacle].extend(entries)
                
                except Exception as e:
                    st.warning(f"Could not process sheet '{sheet_name}' in {file.name}: {e}")
            
            # Merge file results into all results
            for receptacle, entries in file_results.items():
                if receptacle not in all_results:
                    all_results[receptacle] = []
                all_results[receptacle].extend(entries)
            
        except Exception as e:
            st.error(f"Error processing {file.name}: {e}")
    
    status_text.text("Processing complete!")
    return all_results, all_columns

def main():
    # Sidebar for receptacle patterns
    with st.sidebar:
        st.header("Receptacle Patterns")
        
        # Default patterns
        default_patterns = [
            "L5-20R", "L6-20R", "L14-20R", "L15-20R", "L21-20R",
            "L5-30R", "L6-30R", "L14-30R", "L15-30R", "L21-30R",
            "460C9W", "460C15W", "460C20W", "460C30W", "460C50W",
            "CS6365C", "CS6375C", "CS8165C", "CS8265C", "CS8365C"
        ]
        
        # Allow users to edit the patterns
        pattern_text = st.text_area(
            "Receptacle patterns to search for (one per line):",
            value="\n".join(default_patterns),
            height=200
        )
        
        receptacle_patterns = [p.strip() for p in pattern_text.split('\n') if p.strip()]
        
        st.write(f"Searching for {len(receptacle_patterns)} patterns")
    
    # Main content area
    col1, col2 = st.columns([2, 1])
    
    with col1:
        st.header("File Processing")
        
        # Example files section
        st.subheader("Example Files")
        example_files_dir = Path("attached_assets")
        
        if example_files_dir.exists():
            example_files = [f for f in example_files_dir.glob("*.xlsx") if f.is_file()]
            
            if example_files:
                selected_examples = []
                cols = st.columns(3)
                
                for i, file_path in enumerate(example_files):
                    with cols[i % 3]:
                        if st.checkbox(file_path.name, key=f"example_{i}"):
                            selected_examples.append(file_path)
                
                if selected_examples and st.button("Process Example Files"):
                    # Convert Path objects to file-like objects
                    file_objects = []
                    for path in selected_examples:
                        with open(path, 'rb') as f:
                            file_obj = io.BytesIO(f.read())
                            file_obj.name = path.name
                            file_objects.append(file_obj)
                    
                    progress_bar = st.progress(0)
                    status_text = st.empty()
                    
                    results, all_columns = process_files(file_objects, receptacle_patterns, progress_bar, status_text)
                    
                    if results:
                        st.success(f"Found {sum(len(entries) for entries in results.values())} total matches!")
                        
                        # Create Order Entry DataFrame
                        order_entry_df = create_order_entry_df(results, all_columns)
                        
                        # Display results
                        st.subheader("Order Entry Results")
                        st.dataframe(order_entry_df, use_container_width=True)
                        
                        # Create downloads for individual receptacle types
                        st.subheader("Download Individual Files")
                        
                        # Group by receptacle type for individual downloads
                        receptacle_groups = {}
                        for _, row in order_entry_df.iterrows():
                            # Extract receptacle type from description
                            desc = row['Description']
                            for pattern in receptacle_patterns:
                                if pattern in desc:
                                    if pattern not in receptacle_groups:
                                        receptacle_groups[pattern] = []
                                    receptacle_groups[pattern].append(row)
                                    break
                        
                        # Create download buttons for each group
                        download_cols = st.columns(3)
                        col_idx = 0
                        
                        for receptacle_type, rows in receptacle_groups.items():
                            with download_cols[col_idx % 3]:
                                # Create DataFrame for this receptacle type
                                type_df = pd.DataFrame(rows)
                                
                                # Create Excel file in memory
                                output = io.BytesIO()
                                with pd.ExcelWriter(output, engine='openpyxl') as writer:
                                    type_df.to_excel(writer, index=False, sheet_name='Order Entry')
                                
                                output.seek(0)
                                
                                st.download_button(
                                    label=f"📥 {receptacle_type} ({len(rows)} items)",
                                    data=output.getvalue(),
                                    file_name=f"OrderEntry_{receptacle_type}.xlsx",
                                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                                )
                            col_idx += 1
                        
                        # Combined download
                        st.subheader("Download Combined File")
                        output = io.BytesIO()
                        with pd.ExcelWriter(output, engine='openpyxl') as writer:
                            order_entry_df.to_excel(writer, index=False, sheet_name='Order Entry')
                        
                        output.seek(0)
                        
                        st.download_button(
                            label="📥 Download Complete Order Entry File",
                            data=output.getvalue(),
                            file_name="OrderEntry_Complete.xlsx",
                            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                        )
                    
                    else:
                        st.warning("No receptacle patterns found in the example files.")
        
        # File upload section
        st.subheader("Upload Your Files")
        uploaded_files = st.file_uploader(
            "Choose Excel files",
            type=['xlsx', 'xls'],
            accept_multiple_files=True
        )
        
        if uploaded_files and st.button("Process Uploaded Files"):
            progress_bar = st.progress(0)
            status_text = st.empty()
            
            results, all_columns = process_files(uploaded_files, receptacle_patterns, progress_bar, status_text)
            
            if results:
                st.success(f"Found {sum(len(entries) for entries in results.values())} total matches!")
                
                # Create Order Entry DataFrame
                order_entry_df = create_order_entry_df(results, all_columns)
                
                # Display results
                st.subheader("Order Entry Results")
                st.dataframe(order_entry_df, use_container_width=True)
                
                # Download functionality (same as example files)
                st.subheader("Download Results")
                output = io.BytesIO()
                with pd.ExcelWriter(output, engine='openpyxl') as writer:
                    order_entry_df.to_excel(writer, index=False, sheet_name='Order Entry')
                
                output.seek(0)
                
                st.download_button(
                    label="📥 Download Order Entry File",
                    data=output.getvalue(),
                    file_name="OrderEntry_Results.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                )
            
            else:
                st.warning("No receptacle patterns found in the uploaded files.")
    
    with col2:
        st.header("Instructions")
        st.markdown("""
        ### How to use:
        
        1. **Select Example Files**: Choose from the available example files to test the processor
        
        2. **Upload Your Files**: Upload your own Excel files for processing
        
        3. **Customize Patterns**: Edit the receptacle patterns in the sidebar to match your specific needs
        
        4. **Process**: Click the process button to analyze the files
        
        5. **Download**: Get individual files by receptacle type or a combined file
        
        ### Features:
        - ✅ Finds receptacle patterns across all sheets
        - ✅ Extracts length and pigtail length data
        - ✅ Default pigtail length of "10" for empty cells
        - ✅ Order Entry format output
        - ✅ Individual downloads by receptacle type
        - ✅ Comprehensive data transformation
        """)

if __name__ == "__main__":
    main()