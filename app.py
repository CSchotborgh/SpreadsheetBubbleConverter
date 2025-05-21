import streamlit as st
import pandas as pd
import io
from excel_transformer import ExcelTransformer
from utils import preview_dataframe, get_download_link

st.set_page_config(
    page_title="Excel Master Bubble Format Transformer",
    page_icon="📊",
    layout="wide"
)

def main():
    st.title("Excel Master Bubble Format Transformer")
    
    st.markdown("""
    This application helps you transform Excel files into the Master Bubble Format.
    Upload one or multiple Excel files, preview the transformation, and download the result.
    """)
    
    # File upload section
    st.header("Upload Excel Files")
    uploaded_files = st.file_uploader(
        "Upload Excel (.xlsx) files",
        type=["xlsx"],
        accept_multiple_files=True
    )
    
    if not uploaded_files:
        st.info("Please upload one or more Excel files to begin transformation.")
        return
    
    transformer = ExcelTransformer()
    
    # Process each uploaded file
    st.header("File Processing")
    
    transformed_data = {}
    
    for uploaded_file in uploaded_files:
        st.subheader(f"Processing: {uploaded_file.name}")
        
        # Create two columns for original and transformed data
        col1, col2 = st.columns(2)
        
        try:
            # Read the Excel file
            df_original = pd.read_excel(uploaded_file)
            
            with col1:
                st.write("Original Data:")
                preview_dataframe(df_original)
            
            # Transform the data
            df_transformed = transformer.transform(df_original)
            
            with col2:
                st.write("Transformed Data (Master Bubble Format):")
                preview_dataframe(df_transformed)
            
            # Store the transformed dataframe for later download
            transformed_data[uploaded_file.name] = df_transformed
            
            st.success(f"Successfully transformed {uploaded_file.name}")
            
        except Exception as e:
            st.error(f"Error processing {uploaded_file.name}: {str(e)}")
    
    # Download section
    if transformed_data:
        st.header("Download Transformed Files")
        
        for filename, df in transformed_data.items():
            # Generate a new filename with "bubble_format_" prefix
            new_filename = f"bubble_format_{filename}"
            
            # Convert DataFrame to Excel bytes
            excel_bytes = io.BytesIO()
            with pd.ExcelWriter(excel_bytes, engine='openpyxl') as writer:
                df.to_excel(writer, index=False, sheet_name='Master Bubble Format')
            
            # Generate download link
            download_link = get_download_link(excel_bytes, new_filename)
            st.markdown(f"Download {new_filename}: {download_link}", unsafe_allow_html=True)
        
        # Batch download option for all files
        if len(transformed_data) > 1:
            st.subheader("Batch Download")
            st.write("Coming soon: Option to download all transformed files as a single ZIP archive.")

if __name__ == "__main__":
    main()
