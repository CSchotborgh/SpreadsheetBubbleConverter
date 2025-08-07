# API Reference

This document provides detailed API reference for the Excel Master Bubble Format Transformer's core functions and classes.

## Table of Contents

1. [Core Classes](#core-classes)
2. [Pattern Recognition API](#pattern-recognition-api)
3. [Column Mapping API](#column-mapping-api)
4. [Export System API](#export-system-api)
5. [Utility Functions](#utility-functions)
6. [Error Handling](#error-handling)

## Core Classes

### `ExcelParser`

Handles efficient reading and parsing of Excel files.

```python
class ExcelParser:
    def __init__(self, chunk_size: int = 10000)
```

#### Methods

##### `get_sheet_names_from_file(file) -> List[str]`

Get all sheet names from an Excel file with memory optimization.

**Parameters:**
- `file`: File path (string) or uploaded file object

**Returns:**
- List of sheet names

**Example:**
```python
parser = ExcelParser()
sheets = parser.get_sheet_names_from_file("example.xlsx")
# Returns: ['Sheet1', 'Data', 'Summary']
```

##### `read_excel_efficiently(file, sheet_name=None, chunk_size=10000) -> pd.DataFrame`

Read Excel files efficiently with memory optimization for large datasets.

**Parameters:**
- `file`: File path or uploaded file object
- `sheet_name`: Optional sheet name (defaults to first sheet)
- `chunk_size`: Chunk size for large files (default: 10000)

**Returns:**
- pandas DataFrame

**Example:**
```python
parser = ExcelParser()
df = parser.read_excel_efficiently("large_file.xlsx", "Sheet1")
```

## Pattern Recognition API

### `PatternRecognitionEngine`

Advanced receptacle pattern detection with compiled regex patterns.

```python
class PatternRecognitionEngine:
    def __init__(self, patterns: List[str])
```

#### Methods

##### `find_patterns_in_chunk(chunk: pd.DataFrame, chunk_id: int) -> Dict`

Process data chunk for pattern recognition.

**Parameters:**
- `chunk`: DataFrame chunk to process
- `chunk_id`: Unique identifier for the chunk

**Returns:**
- Dictionary mapping receptacle patterns to found matches

**Example:**
```python
patterns = ["HBL2E2", "L14-30R", "L5-30R"]
engine = PatternRecognitionEngine(patterns)

chunk_results = engine.find_patterns_in_chunk(df_chunk, 0)
# Returns: {"HBL2E2": [match_data], "L14-30R": [match_data]}
```

### Supported Patterns

The system recognizes 39+ receptacle patterns including:

| Pattern | Description | Variants Detected |
|---------|-------------|-------------------|
| `HBL2E2` | Hubbell 2-pole receptacle | `HBL2E2`, `HBL 2E2`, `HBL2E2(15A)` |
| `L14-30R` | NEMA L14-30 receptacle | `L14-30R`, `L14-30`, `L1430R` |
| `L5-30R` | NEMA L5-30 receptacle | `L5-30R`, `L5-30`, `L530R` |
| `HBL2326I` | Hubbell 2326 series | `HBL2326I`, `HBL 2326I`, `2326I` |

## Column Mapping API

### `IntelligentColumnMapper`

Content-aware column mapping using natural language processing techniques.

```python
class IntelligentColumnMapper:
    def __init__(self)
```

#### Methods

##### `create_flexible_column_mapping(columns: List[str]) -> Dict[str, str]`

Create intelligent column mappings based on content and position analysis.

**Parameters:**
- `columns`: List of column names from the DataFrame

**Returns:**
- Dictionary mapping original column names to standardized field names

**Example:**
```python
mapper = IntelligentColumnMapper()
columns = ["Cable Length (ft)", "Unit Price", "Source 1", "Rack Position"]

mappings = mapper.create_flexible_column_mapping(columns)
# Returns: {
#     "Cable Length (ft)": "Whip Length (ft)",
#     "Unit Price": "Source Pricing",
#     "Source 1": "WHIP LABEL SOURCE 1",
#     "Rack Position": "RACK#"
# }
```

##### `analyze_column_semantics(column_name: str, sample_data=None) -> Dict`

Analyze column semantics using multiple techniques.

**Parameters:**
- `column_name`: Name of the column to analyze
- `sample_data`: Optional sample data for content analysis

**Returns:**
- Dictionary containing semantic analysis results

### Mapping Rules

#### Length Indicators
- **Patterns**: `length`, `len`, `ft`, `feet`, `distance`
- **Context**: `whip`, `cable`, `cord`, `wire`
- **Target**: `Whip Length (ft)`

#### Source Indicators
- **Patterns**: `source`, `from`, `origin`, `start`
- **Numbers**: `1`, `one`, `first` → `WHIP LABEL SOURCE 1`
- **Numbers**: `2`, `two`, `second` → `WHIP LABEL SOURCE 2`

#### Pricing Indicators
- **Patterns**: `price`, `cost`, `rate`, `dollar`, `$`, `amount`
- **Target**: `Source Pricing`

## Export System API

### `ExportWizard`

Flexible export system with multiple formats and customization options.

```python
class ExportWizard:
    def __init__(self)
```

#### Methods

##### `render_export_interface(data: Dict) -> None`

Render the export wizard interface in Streamlit.

**Parameters:**
- `data`: Dictionary containing processed receptacle data

##### `export_to_excel(data: pd.DataFrame, filename: str) -> bytes`

Export data to Excel format.

**Parameters:**
- `data`: DataFrame to export
- `filename`: Name for the exported file

**Returns:**
- Bytes object containing Excel file data

**Example:**
```python
wizard = ExportWizard()
excel_bytes = wizard.export_to_excel(processed_df, "export.xlsx")

# In Streamlit
st.download_button(
    label="Download Excel",
    data=excel_bytes,
    file_name="export.xlsx",
    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
)
```

### Export Templates

#### Standard Order Entry
```python
{
    'name': 'Standard Order Entry',
    'columns': [
        'Item', 'Qty', 'Receptacle', 'Whip Length (ft)',
        'Source Pricing', 'Whip Label Source 1', 'Whip Label Source 2',
        'Source File', 'Source Sheet'
    ]
}
```

#### Pricing Analysis
```python
{
    'name': 'Pricing Analysis', 
    'columns': [
        'Receptacle', 'Whip Length (ft)', 'Source Pricing',
        'Calculated Cost', 'Markup %', 'Profit Margin'
    ]
}
```

## Utility Functions

### Data Processing

##### `process_files(files, patterns, progress_bar, status_text) -> Tuple[Dict, Set]`

Process a list of files to find receptacle patterns with performance optimization.

**Parameters:**
- `files`: List of file objects or paths
- `patterns`: List of receptacle patterns to search for
- `progress_bar`: Streamlit progress bar object
- `status_text`: Streamlit text object for status updates

**Returns:**
- Tuple of (results_dict, all_columns_set)

##### `create_order_entry_df(results: Dict, all_columns: Set) -> Dict[str, pd.DataFrame]`

Transform results into Order Entry format DataFrame.

**Parameters:**
- `results`: Dictionary of pattern matching results
- `all_columns`: Set of all discovered columns

**Returns:**
- Dictionary containing 'Order Entry' DataFrame

### Pricing Functions

##### `calculate_pricing(receptacle: str, length: float, wire_gauge=12, conduit_size="3/4") -> float`

Calculate real-time pricing based on industry standards.

**Parameters:**
- `receptacle`: Receptacle pattern name
- `length`: Cable length in feet
- `wire_gauge`: Wire gauge (default: 12)
- `conduit_size`: Conduit size (default: "3/4")

**Returns:**
- Calculated price with markup

**Example:**
```python
price = calculate_pricing("HBL2E2", 25.0, 12, "3/4")
# Returns: 156.25 (calculated with 35% markup)
```

### Validation Functions

##### `validate_length_value(value: Any) -> Optional[int]`

Validate and clean length values.

**Parameters:**
- `value`: Raw length value from Excel

**Returns:**
- Cleaned integer length or None if invalid

**Example:**
```python
length = validate_length_value("25 ft")     # Returns: 25
length = validate_length_value("invalid")   # Returns: None
```

##### `extract_numeric_value(text: str) -> Optional[float]`

Extract numeric value from text containing units or formatting.

**Parameters:**
- `text`: Text string potentially containing numeric value

**Returns:**
- Extracted numeric value or None

**Example:**
```python
value = extract_numeric_value("$125.50")    # Returns: 125.50
value = extract_numeric_value("25 feet")    # Returns: 25.0
```

## Performance Optimization Functions

### Memory Management

##### `ChunkedProcessor.calculate_optimal_chunk_size(dataset_size: int, memory_mb=512) -> int`

Calculate optimal chunk size based on dataset size and available memory.

**Parameters:**
- `dataset_size`: Total number of rows in dataset
- `memory_mb`: Available memory in megabytes

**Returns:**
- Optimal chunk size for processing

##### `MemoryManager.monitor_and_cleanup(force=False) -> None`

Monitor memory usage and trigger cleanup if needed.

**Parameters:**
- `force`: Force cleanup regardless of thresholds

## Error Handling

### Exception Classes

#### `PatternNotFoundError`
```python
class PatternNotFoundError(Exception):
    """Raised when no patterns are found in the data"""
    pass
```

#### `InvalidFileFormatError`
```python
class InvalidFileFormatError(Exception):
    """Raised when file format is not supported"""
    pass
```

#### `DataProcessingError`
```python
class DataProcessingError(Exception):
    """Raised during data processing operations"""
    pass
```

### Error Handler

##### `ErrorHandler.handle_processing_error(operation: str, error: Exception, context=None) -> None`

Handle processing errors with context and user-friendly messages.

**Parameters:**
- `operation`: Name of the operation that failed
- `error`: Exception object
- `context`: Optional context information

## Configuration

### Application Settings

```python
class Config:
    # File processing
    MAX_FILE_SIZE_MB = 200
    SUPPORTED_FORMATS = ['.xlsx', '.xls']
    DEFAULT_CHUNK_SIZE = 10000
    
    # Pattern recognition
    PATTERN_CACHE_SIZE = 100
    REGEX_FLAGS = re.IGNORECASE | re.MULTILINE
    
    # Performance
    MEMORY_THRESHOLD = 0.8
    CLEANUP_FREQUENCY = 5
    GC_THRESHOLD = 1000
    
    # Export
    DEFAULT_EXPORT_FORMAT = 'xlsx'
    MAX_PREVIEW_ROWS = 1000
```

## Usage Examples

### Complete Processing Pipeline

```python
from excel_transformer import *

# Initialize components
parser = ExcelParser()
pattern_engine = PatternRecognitionEngine([
    "HBL2E2", "L14-30R", "L5-30R"
])
mapper = IntelligentColumnMapper()
export_wizard = ExportWizard()

# Process file
df = parser.read_excel_efficiently("data.xlsx")
patterns_found = pattern_engine.find_patterns_in_chunk(df, 0)
column_mappings = mapper.create_flexible_column_mapping(df.columns)

# Transform to Master Bubble format
order_entry_data = create_order_entry_df(patterns_found, set(df.columns))

# Export results
export_wizard.export_to_excel(
    order_entry_data['Order Entry'], 
    "master_bubble_export.xlsx"
)
```

### Custom Pattern Detection

```python
# Add custom patterns
custom_patterns = ["CUSTOM1", "CUSTOM2", "SPECIAL_OUTLET"]
all_patterns = default_patterns + custom_patterns

engine = PatternRecognitionEngine(all_patterns)
results = engine.find_patterns_in_chunk(df, 0)
```

### Advanced Column Mapping

```python
mapper = IntelligentColumnMapper()

# Analyze specific column
analysis = mapper.analyze_column_semantics(
    "Wire Length (Feet)",
    sample_data=["15", "20", "25", "30"]
)

print(f"Detected field type: {analysis['target_field']}")
print(f"Confidence score: {analysis['confidence_score']}")
```

This API reference provides comprehensive documentation for integrating with and extending the Excel Master Bubble Format Transformer.