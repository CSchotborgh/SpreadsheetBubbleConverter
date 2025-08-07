# Excel Master Bubble Format Transformer

A powerful Streamlit-based web application that intelligently transforms Excel spreadsheets into a consistent Master Bubble format with advanced data validation, pattern recognition, and mapping capabilities.

![Excel Transformer Demo](https://img.shields.io/badge/Streamlit-FF4B4B?style=for-the-badge&logo=Streamlit&logoColor=white)
![Python](https://img.shields.io/badge/Python-3776AB?style=for-the-badge&logo=python&logoColor=white)
![Pandas](https://img.shields.io/badge/Pandas-150458?style=for-the-badge&logo=pandas&logoColor=white)

## 🎯 Overview

This application transforms electrical receptacle data from various Excel formats into a standardized Master Bubble format, making data consistent across different sources. It features intelligent pattern recognition, flexible column mapping, real-time pricing calculations, and customizable export options.

## ✨ Key Features

- **Intelligent Pattern Recognition**: Automatically detects 39+ receptacle patterns with fuzzy matching
- **Flexible Column Mapping**: Smart column detection and mapping based on content analysis
- **Real-time Pricing**: Industry-standard cost calculations with tiered markup structures
- **Performance Optimized**: Chunked processing for large datasets (millions of rows)
- **Custom Export Wizard**: Multiple format options with live preview and filtering
- **Memory Efficient**: Automatic garbage collection and streaming data processing

## 🚀 Quick Start

### Prerequisites

- Python 3.11+
- Git

### Installation

1. **Clone the repository**
   ```bash
   git clone https://github.com/yourusername/excel-master-bubble-transformer.git
   cd excel-master-bubble-transformer
   ```

2. **Install dependencies**
   ```bash
   pip install -r requirements.txt
   ```

3. **Run the application**
   ```bash
   streamlit run app.py --server.port 5000
   ```

4. **Open your browser** to `http://localhost:5000`

## 📁 Project Structure

```
excel-master-bubble-transformer/
├── app.py                          # Main Streamlit application
├── excel_parser.py                 # Excel file parsing utilities  
├── excel_transformer.py            # Data transformation logic
├── utils.py                        # Helper functions and utilities
├── replit.md                       # Project documentation and preferences
├── pyproject.toml                  # Python dependencies
├── .streamlit/
│   └── config.toml                 # Streamlit configuration
├── attached_assets/                # Sample files and lookup data
│   ├── Drawing\ List.xlsx          # Receptacle pattern definitions
│   ├── MasterBubbleUpLookup.xlsx   # Master format reference
│   ├── EXAMPLE02.xlsx              # Sample input files
│   └── ...
└── README.md                       # This file
```

## 🏗️ Architecture

### Core Components

#### 1. **Main Application (`app.py`)**
The central Streamlit application that orchestrates the entire workflow:

```python
def main():
    # File upload interface
    uploaded_files = st.file_uploader(
        "Choose Excel files", 
        type=['xlsx', 'xls'], 
        accept_multiple_files=True
    )
    
    # Process files with performance optimization
    if uploaded_files:
        all_results, all_columns = process_files(
            uploaded_files, 
            receptacle_patterns, 
            progress_bar, 
            status_text
        )
        
        # Display results and export options
        render_results(all_results)
        render_export_wizard(all_results, all_columns)
```

#### 2. **Pattern Recognition Engine**
Advanced receptacle detection with compiled regex patterns:

```python
def find_receptacles_in_sheet(df, receptacle_patterns, chunk_size=1000):
    # Compile patterns once for performance
    compiled_patterns = {}
    for receptacle in receptacle_patterns:
        search_patterns = [
            re.escape(receptacle),                    # Exact match
            f'\\b{re.escape(receptacle)}\\b',        # Word boundary
            f'{re.escape(receptacle)}\\s*\\([^)]*\\)', # With parentheses
            f'HBL\\s*{re.escape(receptacle)}',       # Hubbell prefix
            f'IG\\s+{re.escape(receptacle)}',        # IG prefix
        ]
        pattern_str = '|'.join(search_patterns)
        compiled_patterns[receptacle] = re.compile(pattern_str, re.IGNORECASE)
    
    # Chunked processing for large datasets
    results = {}
    total_rows = len(df)
    
    for start_idx in range(0, total_rows, chunk_size):
        chunk = df.iloc[start_idx:start_idx + chunk_size]
        # Process chunk with compiled patterns...
```

#### 3. **Intelligent Column Mapping**
Content-aware column detection and mapping:

```python
def create_flexible_column_mapping(columns):
    mappings = {}
    
    for col in columns:
        col_lower = str(col).lower()
        words = re.findall(r'\\b\\w+\\b', col_lower)
        
        # Length indicators
        if any(w in words for w in ['length', 'len', 'ft', 'feet', 'distance']):
            if any(w in words for w in ['whip', 'cable', 'cord']):
                mappings[col] = 'Whip Length (ft)'
        
        # Source indicators
        elif any(w in words for w in ['source', 'from', 'origin']):
            if '1' in col_lower or 'one' in col_lower:
                mappings[col] = 'WHIP LABEL SOURCE 1'
            elif '2' in col_lower or 'two' in col_lower:
                mappings[col] = 'WHIP LABEL SOURCE 2'
        
        # Pricing indicators
        elif any(w in words for w in ['price', 'cost', 'rate', 'dollar']):
            mappings[col] = 'Source Pricing'
    
    return mappings
```

#### 4. **Performance Optimization System**
Memory-efficient processing for large datasets:

```python
def read_excel_efficiently(file, sheet_name=None, chunk_size=10000):
    try:
        if isinstance(file, str):
            with pd.ExcelFile(file, engine='openpyxl') as xlsx_file:
                try:
                    df = pd.read_excel(xlsx_file, sheet_name=sheet_name)
                    return df
                except MemoryError:
                    # Fallback to chunked reading
                    st.warning("Large file detected. Using chunked processing.")
                    chunks = []
                    for chunk in pd.read_excel(xlsx_file, sheet_name=sheet_name, 
                                             chunksize=chunk_size):
                        chunks.append(chunk)
                    return pd.concat(chunks, ignore_index=True)
```

### Data Flow Architecture

```mermaid
graph TD
    A[Excel Files] --> B[File Upload Interface]
    B --> C[Sheet Detection]
    C --> D[Efficient Excel Reading]
    D --> E[Chunked Processing]
    E --> F[Pattern Recognition]
    F --> G[Column Mapping]
    G --> H[Data Transformation]
    H --> I[Pricing Calculation]
    I --> J[Export Wizard]
    J --> K[Formatted Output]
    
    L[Drawing List] --> F
    M[Master Lookup] --> G
```

## 🔧 Key Implementation Details

### Pattern Recognition System

The application supports 39+ receptacle patterns including:

```python
receptacle_patterns = [
    "HBL2E2", "HBL2326I", "HBL2E4", "HBL2R2", "L14-30R",
    "L5-30R", "L6-30R", "HBL2313", "HBL2323", "HBL2349",
    # ... additional patterns
]
```

Each pattern uses multiple regex variations for robust matching:
- Exact string matching
- Word boundary detection  
- Parenthetical variations
- Manufacturer prefix handling
- Case-insensitive search

### Pricing Logic

Real-time pricing calculations with industry-standard markups:

```python
def calculate_pricing(receptacle, length, wire_gauge=12, conduit_size="3/4"):
    # Base material costs
    base_costs = {
        'wire_per_foot': 0.75 if wire_gauge <= 12 else 1.25,
        'conduit_per_foot': 1.50 if conduit_size == "1/2" else 2.00,
        'receptacle_base': 15.00
    }
    
    # Tiered markup structure
    material_cost = (base_costs['wire_per_foot'] * length + 
                    base_costs['conduit_per_foot'] * length + 
                    base_costs['receptacle_base'])
    
    markup = 0.35 if material_cost < 100 else 0.25  # 35% or 25%
    return round(material_cost * (1 + markup), 2)
```

### Memory Management

For large datasets (>10,000 rows), the system automatically:

1. **Adaptive Chunking**: Calculates optimal chunk size
2. **Memory Cleanup**: Garbage collection after processing
3. **Progress Tracking**: Real-time status updates
4. **Streaming Processing**: Handle millions of rows efficiently

```python
# Adaptive chunk sizing
chunk_size = min(1000, max(100, len(df) // 10)) if len(df) > 10000 else len(df)

# Memory cleanup
if len(df) > 5000:
    del df
    gc.collect()
```

## 📊 Export System

### Custom Export Wizard

The export wizard provides:

- **Multiple Formats**: Excel, CSV, Tab-delimited
- **Column Selection**: Choose specific columns
- **Data Filtering**: Filter by receptacle type, length ranges
- **Live Preview**: See results before download
- **Smart Naming**: Auto-generated filenames with timestamps

```python
def render_export_wizard(results, all_columns):
    # Template selection
    template_options = {
        "Standard Order Entry": default_columns,
        "Pricing Analysis": pricing_columns, 
        "Technical Specs": technical_columns,
        "Custom Selection": []
    }
    
    # Real-time filtering
    if filter_empty_rows:
        preview_df = preview_df[preview_df['Whip Length (ft)'].notna()]
    
    # Generate download
    filename = f"master_bubble_export_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
```

## 🚀 Deployment

### Replit Deployment

The application is optimized for Replit deployment:

```toml
# .streamlit/config.toml
[server]
headless = true
address = "0.0.0.0"
port = 5000
```

### Docker Deployment (Optional)

```dockerfile
FROM python:3.11-slim

WORKDIR /app
COPY requirements.txt .
RUN pip install -r requirements.txt

COPY . .
EXPOSE 5000

CMD ["streamlit", "run", "app.py", "--server.port", "5000"]
```

## 🧪 Testing

### Unit Tests

```python
def test_pattern_recognition():
    df = pd.DataFrame({'Column A': ['HBL2E2 receptacle', 'L14-30R outlet']})
    patterns = ['HBL2E2', 'L14-30R']
    results = find_receptacles_in_sheet(df, patterns)
    assert 'HBL2E2' in results
    assert 'L14-30R' in results
```

### Performance Tests

```python
def test_large_dataset_performance():
    # Generate test dataset with 100K rows
    large_df = generate_test_data(100000)
    start_time = time.time()
    
    results = find_receptacles_in_sheet(large_df, test_patterns)
    processing_time = time.time() - start_time
    
    assert processing_time < 30  # Should complete within 30 seconds
    assert len(results) > 0
```

## 🔍 Troubleshooting

### Common Issues

1. **Memory Errors with Large Files**
   ```
   Solution: The app automatically enables chunked processing for files >10K rows
   ```

2. **Pattern Not Detected**
   ```python
   # Add custom pattern to receptacle_patterns list
   receptacle_patterns.append("YOUR_PATTERN")
   ```

3. **Column Mapping Issues**
   ```python
   # Verify column names in create_flexible_column_mapping()
   st.write("Detected columns:", df.columns.tolist())
   ```

## 🚗 Roadmap

- [ ] **Advanced Analytics**: Pattern frequency analysis and trends
- [ ] **API Integration**: REST API for programmatic access
- [ ] **Database Support**: PostgreSQL integration for large datasets
- [ ] **Machine Learning**: Auto-learn new receptacle patterns
- [ ] **Multi-language**: International receptacle standard support

## 🤝 Contributing

1. Fork the repository
2. Create a feature branch (`git checkout -b feature/amazing-feature`)
3. Commit changes (`git commit -m 'Add amazing feature'`)
4. Push to branch (`git push origin feature/amazing-feature`)
5. Open a Pull Request

### Development Setup

```bash
# Install development dependencies
pip install -r requirements-dev.txt

# Run tests
pytest tests/

# Run with hot reload
streamlit run app.py --server.runOnSave true
```

## 📄 License

This project is licensed under the MIT License - see the LICENSE file for details.

## 🙏 Acknowledgments

- **Streamlit** - Amazing web app framework
- **Pandas** - Powerful data manipulation
- **OpenPyXL** - Excel file handling
- **Replit** - Seamless deployment platform

## 📞 Support

For support and questions:
- Create an [Issue](https://github.com/yourusername/excel-master-bubble-transformer/issues)
- Check the [Wiki](https://github.com/yourusername/excel-master-bubble-transformer/wiki)
- Review the [FAQ](https://github.com/yourusername/excel-master-bubble-transformer/wiki/FAQ)

---

Built with ❤️ using Streamlit and Python