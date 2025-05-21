import streamlit as st
import pandas as pd
import io
import os
from excel_parser import (
    get_receptacle_list,
    analyze_excel_file,
    analyze_master_bubble_lookup,
    transform_to_master_bubble
)
from lookup_handler import (
    load_master_lookup,
    match_receptacle_to_order_entry,
    create_merged_entry
)

st.set_page_config(
    page_title="Excel Master Bubble Format Transformer",
    page_icon="📊",
    layout="wide"
)

def main():
    st.title("Excel Master Bubble Format Transformer")
    
    st.markdown("""
    This application helps you transform Excel files containing receptacle information into the standardized Master Bubble Format.
    Upload one or multiple Excel files, identify receptacle numbers, and download the transformed results.
    """)
    
    # Sidebar for selection of pre-loaded example files
    st.sidebar.header("Example Files")
    example_files_dir = "attached_assets"
    
    if os.path.exists(example_files_dir):
        example_files = [f for f in os.listdir(example_files_dir) if f.endswith('.xlsx')]
        selected_examples = st.sidebar.multiselect(
            "Select example files to process",
            example_files,
            help="These are pre-loaded example files in the attached_assets directory"
        )
    else:
        selected_examples = []
        st.sidebar.warning("Example files directory not found")
    
    # File upload section for custom files
    st.header("Upload Excel Files")
    st.markdown("Upload your own Excel files or use the example files from the sidebar.")
    
    uploaded_files = st.file_uploader(
        "Upload Excel (.xlsx) files",
        type=["xlsx"],
        accept_multiple_files=True
    )
    
    # Combine uploaded and selected example files
    all_files = []
    
    # Add uploaded files
    if uploaded_files:
        all_files.extend(uploaded_files)
    
    # Add selected example files
    for example_file in selected_examples:
        file_path = os.path.join(example_files_dir, example_file)
        all_files.append(file_path)
    
    if not all_files:
        st.info("Please upload one or more Excel files or select example files to begin transformation.")
        return
    
    # Master Bubble Lookup
    st.header("Master Bubble Format Configuration")
    
    master_bubble_path = os.path.join(example_files_dir, "MasterBubbleUpLookup.xlsx")
    
    if os.path.exists(master_bubble_path):
        st.success("Master Bubble Lookup file found")
        # Load the Order Entry sheet for reference
        master_lookup_df = load_master_lookup(master_bubble_path)
        if not master_lookup_df.empty:
            st.success("Successfully loaded Order Entry pattern from Master Bubble Lookup file")
        else:
            st.warning("Could not find Order Entry sheet in Master Bubble Lookup file. Using default patterns.")
        master_bubble_format = analyze_master_bubble_lookup(master_bubble_path)
    else:
        st.warning("Master Bubble Lookup file not found. Using default format.")
        master_lookup_df = pd.DataFrame()
        master_bubble_format = {
            'column_structure': [
                'Receptacle Type', 'Description', 'Voltage', 'Amperage', 
                'Phase', 'Whip Length', 'Location', 'Circuit ID', 'Panel',
                'Source File', 'Source Sheet'
            ],
            'receptacle_mapping': {}
        }
    
    # Get the list of receptacle patterns to search for
    receptacle_patterns = get_receptacle_list()
    
    # Add option for users to filter receptacles or add custom ones
    st.subheader("Receptacle Patterns")
    st.markdown("These are the receptacle patterns that will be searched for in the Excel files.")
    
    col1, col2 = st.columns(2)
    
    with col1:
        receptacle_patterns_text = st.text_area(
            "Modify receptacle patterns if needed (one per line):",
            value="\n".join(receptacle_patterns),
            height=300
        )
        receptacle_patterns = [p.strip() for p in receptacle_patterns_text.split("\n") if p.strip()]
    
    with col2:
        st.markdown("### Common Receptacle Patterns:")
        st.markdown("""
        - 460C9W, 460R9W
        - 530C6W, 530R6W
        - 560C6W, 560C9W
        - L5-20R, L5-30R, L6-15R, etc.
        - CS8264C, CS8364C, etc.
        """)
    
    # Process each file
    st.header("Analysis and Transformation")
    
    if st.button("Analyze Files"):
        if not receptacle_patterns:
            st.error("Please enter at least one receptacle pattern to search for.")
            return
        
        all_results = {}
        
        # Progress bar for processing files
        progress_bar = st.progress(0)
        status_text = st.empty()
        
        for i, file in enumerate(all_files):
            status_text.text(f"Processing file {i+1}/{len(all_files)}")
            
            file_name = "unknown_file"
            results = {}
            
            try:
                # Get file path or read from uploaded file
                if isinstance(file, str):  # Example file path
                    file_path = file
                    file_name = os.path.basename(file_path)
                    results = analyze_excel_file(file_path, receptacle_patterns)
                else:  # Uploaded file
                    try:
                        file_name = file.name
                        # Save to temporary file for processing
                        with open(f"temp_{file_name}", "wb") as f:
                            f.write(file.getvalue())
                        results = analyze_excel_file(f"temp_{file_name}", receptacle_patterns)
                        # Clean up temp file
                        if os.path.exists(f"temp_{file_name}"):
                            os.remove(f"temp_{file_name}")
                    except Exception as e:
                        st.error(f"Error processing uploaded file: {str(e)}")
                        results = {}
                
                # Add results to all_results
                for receptacle, data in results.items():
                    if receptacle not in all_results:
                        all_results[receptacle] = []
                    all_results[receptacle].extend(data)
                
                # Update progress
                progress_bar.progress((i + 1) / len(all_files))
                
            except Exception as e:
                st.error(f"Error processing {file_name}: {str(e)}")
        
        # Clear progress indicators
        progress_bar.empty()
        status_text.empty()
        
        # Display results
        if all_results:
            # Bold and large success message showing the count of receptacles found
            receptacle_count = len(all_results)
            st.markdown(f"<h2 style='color: green; text-align: center;'>EXAMPLE Analysis complete! Found data for ({receptacle_count}) different receptacle types.</h2>", unsafe_allow_html=True)
            
            # Transform to Master Bubble Format based on Order Entry patterns
            merged_results = []
            
            # Process each found receptacle
            for receptacle, data_rows in all_results.items():
                # Find matching row in Master Order Entry
                master_row = match_receptacle_to_order_entry(receptacle, master_lookup_df)
                
                # For each instance of this receptacle found in the source files
                for row_data in data_rows:
                    # Create merged entry combining Order Entry pattern with source data
                    source_file = row_data.get('_source_file', 'Unknown')
                    source_sheet = row_data.get('_source_sheet', 'Unknown')
                    merged_entry = create_merged_entry(row_data, master_row, source_file, source_sheet)
                    
                    # Ensure Receptacle Type is set
                    if 'Receptacle Type' not in merged_entry or not merged_entry['Receptacle Type']:
                        merged_entry['Receptacle Type'] = receptacle
                    
                    merged_results.append(merged_entry)
            
            # Create DataFrame from merged results
            if merged_results:
                transformed_df = pd.DataFrame(merged_results)
                
                # Ensure all expected columns exist
                expected_columns = [
                    'Receptacle Type', 'Description', 'Voltage', 'Amperage', 
                    'Phase', 'Whip Length', 'Location', 'Circuit ID', 'Panel',
                    'Source File', 'Source Sheet'
                ]
                
                for col in expected_columns:
                    if col not in transformed_df.columns:
                        transformed_df[col] = ''
                
                # Reorder columns to match expected format
                transformed_df = transformed_df[expected_columns]
            else:
                # Create empty DataFrame with expected columns if no results found
                transformed_df = pd.DataFrame(columns=[
                    'Receptacle Type', 'Description', 'Voltage', 'Amperage', 
                    'Phase', 'Whip Length', 'Location', 'Circuit ID', 'Panel',
                    'Source File', 'Source Sheet'
                ])
            
            # Display the transformed data
            st.subheader("Transformed Data (Master Bubble Format)")
            st.dataframe(transformed_df)
            
            # Download section with clear attention-grabbing styling
            st.markdown("---")
            st.markdown("<h2 style='text-align: center; color: #1E88E5; background-color: #f0f8ff; padding: 10px; border-radius: 5px;'>🔽 DOWNLOAD READY 🔽</h2>", unsafe_allow_html=True)
            
            # First, save the file to a temporary location
            temp_file_path = "PreSalOutput.xls"
            transformed_df.to_excel(temp_file_path, index=False, sheet_name='Master Bubble Format', engine='openpyxl')
            
            # Read the file binary data
            with open(temp_file_path, "rb") as file:
                file_data = file.read()
            
            # Use a container with custom styling
            download_container = st.container()
            with download_container:
                st.markdown("<div style='text-align: center; padding: 20px; background-color: #e6f7ff; border-radius: 10px; border: 2px solid #1E88E5;'>", unsafe_allow_html=True)
                
                st.markdown("<h3 style='color: #1E88E5;'>Your transformed data is ready!</h3>", unsafe_allow_html=True)
                st.markdown("<p>Click the button below to download your file:</p>", unsafe_allow_html=True)
                
                col1, col2, col3 = st.columns([1, 2, 1])
                with col2:
                    # Create a clearer download button with a more prominent styling
                    download_button = st.download_button(
                        label="DOWNLOAD PreSalOutput.xls",
                        data=file_data,
                        file_name="PreSalOutput.xls",
                        mime="application/vnd.ms-excel",
                        use_container_width=True,
                        key="download_button"
                    )
                
                st.markdown("<p style='font-style: italic; margin-top: 10px;'>The file is formatted according to the Master Bubble Order Entry pattern</p>", unsafe_allow_html=True)
                st.markdown("</div>", unsafe_allow_html=True)
            
            # Display details for each receptacle type
            st.subheader("Detailed Results by Receptacle Type")
            
            for receptacle, data in all_results.items():
                with st.expander(f"{receptacle} ({len(data)} occurrences)"):
                    for i, item in enumerate(data):
                        st.markdown(f"**Source:** {item.get('_source_file', 'Unknown file')}, Sheet: {item.get('_source_sheet', 'Unknown sheet')}")
                        
                        # Create a clean DataFrame for display (remove special fields)
                        display_data = {}
                        for k, v in item.items():
                            if isinstance(k, str) and k.startswith('_'):
                                continue
                            display_data[k] = v
                        st.dataframe(pd.DataFrame([display_data]))
                        
                        if i < len(data) - 1:
                            st.markdown("---")
        else:
            st.warning("No receptacle patterns were found in the uploaded files.")

if __name__ == "__main__":
    main()