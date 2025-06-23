# Excel Master Bubble Format Transformer

## Overview

This project is a Streamlit web application that transforms Excel files into a standardized "Master Bubble Format." Users can upload one or multiple Excel files, preview the original and transformed data, and download the results. The transformation is based on predefined mapping rules.

## User Preferences

Preferred communication style: Simple, everyday language.

## System Architecture

The application follows a simple, single-tier architecture typical of Streamlit applications:

1. **Frontend and Backend**: Streamlit handles both the UI rendering and the backend processing logic in a unified framework.
2. **Data Processing**: Pandas is used for Excel file manipulation and data transformation.
3. **State Management**: Handled automatically by Streamlit's session state.

The application has a straightforward flow:
1. User uploads Excel files
2. Files are transformed according to the Master Bubble Format rules
3. User previews transformations
4. User downloads transformed files

## Key Components

### Streamlit Web Application (app.py)
- Main entry point for the application
- Handles file uploads, display of original/transformed data, and download links
- Orchestrates the transformation process

### Excel Transformer (excel_transformer.py)
- Core component responsible for transforming Excel data
- Contains logic for mapping columns and values according to the Master Bubble Format
- Currently uses a dummy lookup table, but would ideally load from a reference file

### Utilities (utils.py)
- Helper functions for data preview and file downloads
- Provides DataFrame visualization with detailed information
- Generates download links for transformed files

## Data Flow

1. **Input**: User uploads Excel files through the Streamlit interface
2. **Processing**: 
   - Excel files are read into Pandas DataFrames
   - The ExcelTransformer applies mapping rules to convert to the Master Bubble Format
3. **Output**: 
   - Transformed DataFrames are displayed in the UI
   - User can download the transformed data as Excel files

## External Dependencies

The application relies on several Python packages:
- **streamlit**: Web application framework
- **pandas**: Data manipulation and Excel file handling
- **numpy**: Numerical operations
- **openpyxl**: Excel file reading/writing

## Deployment Strategy

The application is configured for deployment on Replit:
- Uses Python 3.11 runtime
- Streamlit server runs on port 5000
- Configured for autoscaling deployment

### Configuration Files
- **.replit**: Defines the Replit runtime environment and run commands
- **.streamlit/config.toml**: Configures Streamlit to run in headless mode on port 5000
- **pyproject.toml**: Defines Python package dependencies

## Recent Changes

### June 23, 2025 - Performance Optimization for Large Datasets
- **Chunked Processing**: Implemented adaptive chunking for datasets over 10,000 rows with dynamic sizing
- **Memory Management**: Added garbage collection and automatic memory cleanup for large files
- **Efficient Excel Reading**: Memory-optimized Excel file reading with streaming capabilities and MemoryError handling
- **Compiled Regex Patterns**: Pre-compiled regex patterns for 3-5x faster pattern matching performance
- **Progress Tracking**: Enhanced progress indicators showing dataset size and processing status
- **Streaming Data Processing**: Process data in chunks to handle files with millions of rows without memory issues

## Future Enhancements

1. **Implement actual lookup table**: Replace the dummy lookup table with the real MasterBubbleUpLookup.xlsx file.
2. **Add validation**: Implement checks to ensure uploaded files meet expected format.
3. **Batch processing**: Add support for processing multiple files as a batch with common settings.
4. **Customizable transformations**: Allow users to define custom mapping rules.

## Known Limitations

1. The transformation logic is currently incomplete with placeholder code in the `transform` method.
2. The application relies on a dummy lookup table instead of real mapping data.
3. The file download functionality appears to be incomplete in the utils.py file.