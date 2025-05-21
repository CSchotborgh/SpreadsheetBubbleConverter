import streamlit as st
import base64
import pandas as pd

def preview_dataframe(df, max_rows=10):
    """
    Display a preview of a DataFrame with options to see more details.
    
    Args:
        df (pd.DataFrame): DataFrame to preview
        max_rows (int): Maximum number of rows to display by default
    """
    # Show basic information about the DataFrame
    st.write(f"Shape: {df.shape[0]} rows × {df.shape[1]} columns")
    
    # Preview the data
    st.dataframe(df.head(max_rows))
    
    # Show column information in an expandable section
    with st.expander("Column Information"):
        col_info = pd.DataFrame({
            'Column': df.columns,
            'Type': df.dtypes.astype(str),
            'Non-Null Count': df.count().values,
            'Null Count': df.isnull().sum().values,
            'Null %': (df.isnull().sum() / len(df) * 100).round(2).astype(str) + '%'
        })
        st.dataframe(col_info)
    
    # Option to view all data
    if df.shape[0] > max_rows:
        with st.expander(f"View all {df.shape[0]} rows"):
            st.dataframe(df)

def get_download_link(excel_bytes, filename):
    """
    Generate a download link for the transformed Excel file.
    
    Args:
        excel_bytes (io.BytesIO): BytesIO object containing the Excel file
        filename (str): Name to give the downloaded file
        
    Returns:
        str: HTML link for downloading the file
    """
    # Reset the pointer to the start
    excel_bytes.seek(0)
    
    # Get the byte content
    b64 = base64.b64encode(excel_bytes.read()).decode()
    
    # Create the download link
    href = f'<a href="data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,{b64}" download="{filename}">Click here to download</a>'
    
    return href

def display_error_message(message):
    """
    Display a formatted error message.
    
    Args:
        message (str): Error message to display
    """
    st.error(f"Error: {message}")
    st.markdown("""
    ### Troubleshooting Tips:
    1. Ensure your Excel file is in .xlsx format
    2. Check that the file isn't password protected
    3. Verify the file isn't corrupt by opening it in Excel
    """)
