# Technical Implementation Guide

This guide provides detailed technical information about how the Excel Master Bubble Format Transformer is built, including architecture decisions, implementation patterns, and performance optimizations.

## Table of Contents

1. [System Architecture](#system-architecture)
2. [Core Components](#core-components)
3. [Data Processing Pipeline](#data-processing-pipeline)
4. [Performance Optimizations](#performance-optimizations)
5. [Pattern Recognition System](#pattern-recognition-system)
6. [Column Mapping Intelligence](#column-mapping-intelligence)
7. [Export System Architecture](#export-system-architecture)
8. [Memory Management](#memory-management)
9. [Error Handling](#error-handling)
10. [Testing Strategy](#testing-strategy)

## System Architecture

### High-Level Architecture

The application follows a layered architecture pattern optimized for Streamlit:

```
┌─────────────────────────────────────────────────────────────┐
│                    Presentation Layer                       │
│              (Streamlit UI Components)                      │
├─────────────────────────────────────────────────────────────┤
│                    Application Layer                        │
│           (Business Logic & Orchestration)                  │
├─────────────────────────────────────────────────────────────┤
│                    Processing Layer                         │
│        (Data Transformation & Pattern Recognition)          │
├─────────────────────────────────────────────────────────────┤
│                     Data Layer                             │
│              (Excel Files & Lookup Tables)                  │
└─────────────────────────────────────────────────────────────┘
```

### Component Interaction Diagram

```mermaid
graph TB
    UI[Streamlit UI] --> APP[App Controller]
    APP --> PARSER[Excel Parser]
    APP --> TRANSFORMER[Data Transformer]
    APP --> EXPORT[Export System]
    
    PARSER --> PATTERN[Pattern Recognition]
    PARSER --> MAPPING[Column Mapping]
    
    TRANSFORMER --> PRICING[Pricing Engine]
    TRANSFORMER --> VALIDATION[Data Validation]
    
    EXPORT --> WIZARD[Export Wizard]
    EXPORT --> FORMATTER[Data Formatter]
    
    PATTERN --> REGEX[Compiled Regex]
    MAPPING --> INTEL[Intelligence Engine]
    
    subgraph "Performance Layer"
        CHUNK[Chunked Processing]
        MEMORY[Memory Management]
        CACHE[LRU Cache]
    end
    
    PARSER --> CHUNK
    TRANSFORMER --> MEMORY
    MAPPING --> CACHE
```

## Core Components

### 1. Main Application Controller (`app.py`)

The central orchestrator that manages the application lifecycle:

```python
class ApplicationController:
    def __init__(self):
        self.receptacle_patterns = self.load_receptacle_patterns()
        self.compiled_patterns = self.compile_patterns()
        self.column_mappings = {}
        
    def main(self):
        """Main application entry point"""
        st.set_page_config(
            page_title="Excel Master Bubble Format Transformer",
            page_icon="📊",
            layout="wide"
        )
        
        # Initialize session state
        self.initialize_session_state()
        
        # Render UI components
        self.render_file_upload()
        self.render_processing_controls()
        self.render_results()
        self.render_export_options()
        
    def initialize_session_state(self):
        """Initialize Streamlit session state variables"""
        if 'processed_data' not in st.session_state:
            st.session_state.processed_data = {}
        if 'export_settings' not in st.session_state:
            st.session_state.export_settings = {}
```

### 2. Excel Parser System

Handles efficient reading and parsing of Excel files:

```python
class ExcelParser:
    def __init__(self):
        self.supported_formats = ['.xlsx', '.xls']
        self.chunk_size = 10000
        
    @lru_cache(maxsize=32)
    def get_cached_sheet_names(self, file_hash):
        """Cache sheet names for performance"""
        return self._extract_sheet_names(file_hash)
        
    def read_excel_efficiently(self, file, sheet_name=None):
        """
        Memory-efficient Excel reading with automatic chunking
        for large files
        """
        try:
            if isinstance(file, str):
                return self._read_file_path(file, sheet_name)
            else:
                return self._read_uploaded_file(file, sheet_name)
        except MemoryError:
            return self._read_chunked(file, sheet_name)
            
    def _read_chunked(self, file, sheet_name):
        """Fallback chunked reading for very large files"""
        st.warning("Large file detected. Using chunked processing.")
        chunks = []
        
        with pd.ExcelFile(file, engine='openpyxl') as xlsx_file:
            for chunk in pd.read_excel(
                xlsx_file, 
                sheet_name=sheet_name, 
                chunksize=self.chunk_size
            ):
                chunks.append(chunk)
                
        return pd.concat(chunks, ignore_index=True)
```

### 3. Pattern Recognition Engine

Advanced receptacle pattern detection with compiled regex:

```python
class PatternRecognitionEngine:
    def __init__(self, patterns):
        self.patterns = patterns
        self.compiled_patterns = self._compile_patterns()
        self.pattern_cache = {}
        
    def _compile_patterns(self):
        """Pre-compile all regex patterns for performance"""
        compiled = {}
        
        for receptacle in self.patterns:
            search_patterns = [
                re.escape(receptacle),                      # Exact match
                f'\\b{re.escape(receptacle)}\\b',          # Word boundary
                f'{re.escape(receptacle)}\\s*\\([^)]*\\)', # Parentheses
                f'HBL\\s*{re.escape(receptacle)}',         # Hubbell prefix
                f'IG\\s+{re.escape(receptacle)}',          # IG prefix
                f'{re.escape(receptacle)}\\s*-\\s*\\w+',   # Dash variants
            ]
            
            pattern_str = '|'.join(search_patterns)
            compiled[receptacle] = re.compile(pattern_str, re.IGNORECASE)
            
        return compiled
        
    def find_patterns_in_chunk(self, chunk, chunk_id):
        """Process data chunk for pattern recognition"""
        results = {}
        
        for receptacle, compiled_pattern in self.compiled_patterns.items():
            for col in chunk.columns:
                if chunk[col].isna().all():
                    continue
                    
                # Convert to string and search
                col_data = chunk[col].astype(str)
                matches = col_data.str.contains(
                    compiled_pattern, 
                    regex=True, 
                    na=False
                )
                
                if matches.any():
                    matching_rows = chunk[matches].copy()
                    
                    if receptacle not in results:
                        results[receptacle] = []
                        
                    # Process matches
                    for idx, row in matching_rows.iterrows():
                        mapped_data = self._create_mapped_entry(
                            row, col, receptacle, chunk_id
                        )
                        results[receptacle].append(mapped_data)
                        
        return results
```

## Data Processing Pipeline

### Pipeline Stages

1. **File Ingestion**: Upload and validation
2. **Sheet Detection**: Identify available worksheets
3. **Data Loading**: Efficient reading with memory management
4. **Pattern Recognition**: Receptacle detection across all columns
5. **Column Mapping**: Intelligent field mapping
6. **Data Transformation**: Convert to Master Bubble format
7. **Pricing Calculation**: Real-time cost computation
8. **Export Generation**: Multiple format output

### Pipeline Implementation

```python
class DataProcessingPipeline:
    def __init__(self):
        self.stages = [
            self.stage_file_validation,
            self.stage_sheet_detection,
            self.stage_data_loading,
            self.stage_pattern_recognition,
            self.stage_column_mapping,
            self.stage_data_transformation,
            self.stage_pricing_calculation,
            self.stage_export_preparation
        ]
        
    def process(self, files, progress_callback=None):
        """Execute complete processing pipeline"""
        results = {}
        
        for stage_idx, stage in enumerate(self.stages):
            if progress_callback:
                progress = (stage_idx + 1) / len(self.stages)
                progress_callback(progress, stage.__name__)
                
            try:
                results = stage(files, results)
            except Exception as e:
                self.handle_stage_error(stage.__name__, e)
                break
                
        return results
        
    def stage_pattern_recognition(self, files, intermediate_results):
        """Pattern recognition stage with chunked processing"""
        pattern_engine = PatternRecognitionEngine(self.receptacle_patterns)
        
        for file_data in intermediate_results['loaded_data']:
            df = file_data['dataframe']
            
            # Determine optimal chunk size based on data size
            if len(df) > 10000:
                chunk_size = min(1000, max(100, len(df) // 10))
            else:
                chunk_size = len(df)
                
            # Process in chunks
            for start_idx in range(0, len(df), chunk_size):
                chunk = df.iloc[start_idx:start_idx + chunk_size]
                chunk_results = pattern_engine.find_patterns_in_chunk(
                    chunk, start_idx // chunk_size
                )
                
                # Merge results
                self.merge_pattern_results(
                    intermediate_results, chunk_results
                )
                
                # Memory cleanup
                del chunk
                gc.collect()
                
        return intermediate_results
```

## Performance Optimizations

### Chunked Processing

For large datasets (>10,000 rows), the system implements adaptive chunking:

```python
class ChunkedProcessor:
    @staticmethod
    def calculate_optimal_chunk_size(dataset_size, available_memory_mb=512):
        """Calculate optimal chunk size based on dataset and memory"""
        if dataset_size <= 1000:
            return dataset_size
        elif dataset_size <= 10000:
            return min(2000, dataset_size // 2)
        else:
            # Adaptive sizing for very large datasets
            base_size = min(1000, max(100, available_memory_mb // 10))
            return min(base_size, dataset_size // 50)
            
    @staticmethod
    def process_with_chunking(df, processing_func, chunk_size=None):
        """Generic chunked processing wrapper"""
        if chunk_size is None:
            chunk_size = ChunkedProcessor.calculate_optimal_chunk_size(len(df))
            
        results = []
        total_chunks = (len(df) + chunk_size - 1) // chunk_size
        
        for i in range(0, len(df), chunk_size):
            chunk = df.iloc[i:i + chunk_size]
            
            # Show progress for large operations
            if total_chunks > 5:
                progress = (i // chunk_size + 1) / total_chunks
                st.progress(progress, f"Processing chunk {i//chunk_size + 1}/{total_chunks}")
                
            chunk_result = processing_func(chunk)
            results.append(chunk_result)
            
            # Memory management
            del chunk
            if i % (chunk_size * 5) == 0:  # Every 5 chunks
                gc.collect()
                
        return results
```

### Memory Management

Proactive memory management for large file processing:

```python
class MemoryManager:
    def __init__(self):
        self.memory_threshold = 0.8  # 80% memory usage threshold
        self.cleanup_frequency = 5   # Cleanup every N operations
        self.operation_count = 0
        
    def monitor_and_cleanup(self, force=False):
        """Monitor memory usage and trigger cleanup if needed"""
        self.operation_count += 1
        
        if force or self.operation_count % self.cleanup_frequency == 0:
            # Clear Streamlit cache periodically
            if hasattr(st, 'cache_data'):
                st.cache_data.clear()
                
            # Force garbage collection
            collected = gc.collect()
            
            if collected > 0:
                st.info(f"Memory cleanup: freed {collected} objects")
                
    def with_memory_management(self, func):
        """Decorator for automatic memory management"""
        def wrapper(*args, **kwargs):
            try:
                result = func(*args, **kwargs)
                self.monitor_and_cleanup()
                return result
            except MemoryError:
                st.error("Memory limit reached. Processing with reduced chunk size.")
                self.monitor_and_cleanup(force=True)
                raise
        return wrapper
```

### Compiled Regex Performance

Pre-compilation of regex patterns for 3-5x performance improvement:

```python
class OptimizedPatternMatcher:
    def __init__(self, patterns):
        self.pattern_cache = {}
        self.compiled_patterns = self._compile_all_patterns(patterns)
        
    def _compile_all_patterns(self, patterns):
        """Compile all patterns once at initialization"""
        compiled = {}
        
        for pattern_name, pattern_variants in patterns.items():
            # Create comprehensive pattern
            full_pattern = '|'.join([
                f'(?P<{pattern_name}_{i}>{variant})'
                for i, variant in enumerate(pattern_variants)
            ])
            
            # Compile with optimization flags
            compiled[pattern_name] = re.compile(
                full_pattern,
                re.IGNORECASE | re.MULTILINE | re.DOTALL
            )
            
        return compiled
        
    def find_all_matches(self, text_series):
        """Vectorized pattern matching across pandas Series"""
        all_matches = {}
        
        # Convert to string once
        text_data = text_series.astype(str)
        
        for pattern_name, compiled_pattern in self.compiled_patterns.items():
            # Use pandas vectorized string operations
            matches = text_data.str.extractall(compiled_pattern)
            
            if not matches.empty:
                all_matches[pattern_name] = matches
                
        return all_matches
```

## Column Mapping Intelligence

### Intelligent Field Detection

Content-aware column mapping using natural language processing techniques:

```python
class IntelligentColumnMapper:
    def __init__(self):
        self.mapping_rules = self._load_mapping_rules()
        self.semantic_cache = {}
        
    def _load_mapping_rules(self):
        """Define intelligent mapping rules"""
        return {
            'length_indicators': {
                'patterns': ['length', 'len', 'ft', 'feet', 'distance', 'span'],
                'context_patterns': ['whip', 'cable', 'cord', 'wire'],
                'target_field': 'Whip Length (ft)'
            },
            'source_indicators': {
                'patterns': ['source', 'from', 'origin', 'start', 'begin'],
                'number_patterns': ['1', 'one', 'first', '2', 'two', 'second'],
                'target_fields': {
                    '1': 'WHIP LABEL SOURCE 1',
                    '2': 'WHIP LABEL SOURCE 2'
                }
            },
            'pricing_indicators': {
                'patterns': ['price', 'cost', 'rate', 'dollar', '$', 'amount', 'value'],
                'target_field': 'Source Pricing'
            },
            'location_indicators': {
                'patterns': ['row', 'rack', 'position', 'slot'],
                'target_fields': {
                    'row': 'ROW #',
                    'rack': 'RACK#'
                }
            }
        }
        
    def analyze_column_semantics(self, column_name, sample_data=None):
        """Analyze column semantics using multiple techniques"""
        if column_name in self.semantic_cache:
            return self.semantic_cache[column_name]
            
        analysis = {
            'name_tokens': self._tokenize_column_name(column_name),
            'content_pattern': self._analyze_content_pattern(sample_data),
            'position_context': self._analyze_position_context(column_name),
            'confidence_score': 0.0
        }
        
        # Apply mapping rules
        mapping_result = self._apply_mapping_rules(analysis)
        
        # Cache result
        self.semantic_cache[column_name] = mapping_result
        
        return mapping_result
        
    def _tokenize_column_name(self, column_name):
        """Extract meaningful tokens from column name"""
        # Remove common separators and normalize
        normalized = re.sub(r'[_\-\s]+', ' ', str(column_name).lower())
        
        # Extract words, numbers, and special patterns
        tokens = {
            'words': re.findall(r'\\b[a-zA-Z]+\\b', normalized),
            'numbers': re.findall(r'\\b\\d+\\b', normalized),
            'special': re.findall(r'[#$%&]', normalized)
        }
        
        return tokens
        
    def _analyze_content_pattern(self, sample_data):
        """Analyze data content patterns"""
        if sample_data is None or len(sample_data) == 0:
            return {'type': 'unknown', 'confidence': 0.0}
            
        # Remove null values
        clean_data = [x for x in sample_data if pd.notna(x)]
        
        if not clean_data:
            return {'type': 'empty', 'confidence': 1.0}
            
        # Analyze data patterns
        patterns = {
            'numeric': self._is_numeric_pattern(clean_data),
            'length': self._is_length_pattern(clean_data),
            'currency': self._is_currency_pattern(clean_data),
            'alphanumeric': self._is_alphanumeric_pattern(clean_data)
        }
        
        # Return highest confidence pattern
        best_pattern = max(patterns.items(), key=lambda x: x[1]['confidence'])
        return best_pattern[1]
```

## Export System Architecture

### Export Wizard Framework

Flexible export system with multiple formats and customization options:

```python
class ExportWizard:
    def __init__(self):
        self.supported_formats = ['xlsx', 'csv', 'tsv', 'json']
        self.template_registry = self._load_export_templates()
        self.filter_engine = FilterEngine()
        
    def _load_export_templates(self):
        """Load predefined export templates"""
        return {
            'standard_order_entry': {
                'name': 'Standard Order Entry',
                'columns': [
                    'Item', 'Qty', 'Receptacle', 'Whip Length (ft)',
                    'Source Pricing', 'Whip Label Source 1', 'Whip Label Source 2',
                    'Source File', 'Source Sheet'
                ],
                'description': 'Complete order entry format with all fields'
            },
            'pricing_analysis': {
                'name': 'Pricing Analysis',
                'columns': [
                    'Receptacle', 'Whip Length (ft)', 'Source Pricing',
                    'Calculated Cost', 'Markup %', 'Profit Margin'
                ],
                'description': 'Focus on pricing and cost analysis'
            },
            'technical_specs': {
                'name': 'Technical Specifications',
                'columns': [
                    'Receptacle', 'Whip Length (ft)', 'Wire Gauge',
                    'Conduit Size', 'Amp Rating', 'Voltage'
                ],
                'description': 'Technical specifications and ratings'
            }
        }
        
    def render_export_interface(self, data):
        """Render the export wizard interface"""
        st.subheader("🎯 Custom Export Wizard")
        
        # Template selection
        template_options = list(self.template_registry.keys())
        selected_template = st.selectbox(
            "Choose Export Template",
            options=template_options,
            format_func=lambda x: self.template_registry[x]['name']
        )
        
        # Column customization
        available_columns = self._get_available_columns(data)
        
        if selected_template == 'custom':
            selected_columns = st.multiselect(
                "Select Columns",
                options=available_columns,
                default=available_columns[:5]
            )
        else:
            template = self.template_registry[selected_template]
            selected_columns = st.multiselect(
                "Customize Columns",
                options=available_columns,
                default=[col for col in template['columns'] if col in available_columns]
            )
            
        # Filtering options
        filters = self._render_filter_interface(data)
        
        # Live preview
        if selected_columns:
            preview_data = self._generate_preview(data, selected_columns, filters)
            st.subheader("📋 Export Preview")
            st.dataframe(preview_data.head(10), use_container_width=True)
            st.info(f"Preview showing 10 of {len(preview_data)} rows")
            
            # Export buttons
            self._render_export_buttons(preview_data, selected_columns)
            
    def _generate_preview(self, data, columns, filters):
        """Generate filtered preview data"""
        # Convert to DataFrame
        df = self._convert_to_dataframe(data)
        
        # Apply filters
        filtered_df = self.filter_engine.apply_filters(df, filters)
        
        # Select columns
        available_cols = [col for col in columns if col in filtered_df.columns]
        preview_df = filtered_df[available_cols] if available_cols else filtered_df
        
        return preview_df
        
    def _render_export_buttons(self, data, columns):
        """Render export buttons for different formats"""
        col1, col2, col3, col4 = st.columns(4)
        
        with col1:
            if st.button("📊 Export Excel", use_container_width=True):
                self._export_excel(data, columns)
                
        with col2:
            if st.button("📄 Export CSV", use_container_width=True):
                self._export_csv(data, columns)
                
        with col3:
            if st.button("📋 Export TSV", use_container_width=True):
                self._export_tsv(data, columns)
                
        with col4:
            if st.button("🔧 Export JSON", use_container_width=True):
                self._export_json(data, columns)
```

## Error Handling

### Comprehensive Error Management

```python
class ErrorHandler:
    def __init__(self):
        self.error_log = []
        self.warning_threshold = 10
        
    def handle_processing_error(self, operation, error, context=None):
        """Handle processing errors with context"""
        error_info = {
            'timestamp': datetime.now(),
            'operation': operation,
            'error_type': type(error).__name__,
            'error_message': str(error),
            'context': context
        }
        
        self.error_log.append(error_info)
        
        # User-friendly error messages
        if isinstance(error, MemoryError):
            st.error("⚠️ Memory limit reached. Try processing smaller files or restart the application.")
            
        elif isinstance(error, pd.errors.ExcelFileError):
            st.error(f"📂 Excel file error: {error}")
            st.info("Please ensure the file is a valid Excel format (.xlsx or .xls)")
            
        elif isinstance(error, PermissionError):
            st.error("🔒 File permission error. Please check file access rights.")
            
        else:
            st.error(f"❌ Unexpected error in {operation}: {error}")
            
        # Suggest recovery actions
        self._suggest_recovery_actions(error_info)
        
    def _suggest_recovery_actions(self, error_info):
        """Suggest recovery actions based on error type"""
        suggestions = {
            'MemoryError': [
                "Try processing smaller files",
                "Restart the application",
                "Close other browser tabs"
            ],
            'ExcelFileError': [
                "Verify file format is .xlsx or .xls",
                "Try opening the file in Excel first",
                "Check for file corruption"
            ],
            'KeyError': [
                "Check column names in your Excel file",
                "Verify the file structure matches expected format"
            ]
        }
        
        error_type = error_info['error_type']
        if error_type in suggestions:
            st.info("💡 Suggested actions:")
            for suggestion in suggestions[error_type]:
                st.write(f"• {suggestion}")
```

## Testing Strategy

### Unit Test Framework

```python
import pytest
import pandas as pd
from unittest.mock import Mock, patch

class TestPatternRecognition:
    
    @pytest.fixture
    def sample_data(self):
        return pd.DataFrame({
            'Column A': ['HBL2E2 receptacle', 'Standard outlet', 'L14-30R connector'],
            'Column B': ['Cable length 15 ft', 'Wire 20 feet', 'Length: 25'],
            'Column C': ['$125.50', '$89.99', '$200.00']
        })
        
    @pytest.fixture
    def pattern_engine(self):
        patterns = ['HBL2E2', 'L14-30R', 'L5-30R']
        return PatternRecognitionEngine(patterns)
        
    def test_pattern_compilation(self, pattern_engine):
        """Test regex pattern compilation"""
        assert 'HBL2E2' in pattern_engine.compiled_patterns
        assert 'L14-30R' in pattern_engine.compiled_patterns
        
        # Test pattern matching
        pattern = pattern_engine.compiled_patterns['HBL2E2']
        assert pattern.search('HBL2E2 receptacle') is not None
        assert pattern.search('Standard outlet') is None
        
    def test_chunk_processing(self, pattern_engine, sample_data):
        """Test chunked data processing"""
        results = pattern_engine.find_patterns_in_chunk(sample_data, 0)
        
        assert 'HBL2E2' in results
        assert 'L14-30R' in results
        assert len(results['HBL2E2']) > 0
        assert len(results['L14-30R']) > 0
        
    def test_column_mapping(self):
        """Test intelligent column mapping"""
        mapper = IntelligentColumnMapper()
        
        # Test length column detection
        length_mapping = mapper.analyze_column_semantics(
            'Cable Length (ft)',
            sample_data=['15', '20', '25']
        )
        assert length_mapping['target_field'] == 'Whip Length (ft)'
        
        # Test pricing column detection
        price_mapping = mapper.analyze_column_semantics(
            'Unit Price',
            sample_data=['$125.50', '$89.99', '$200.00']
        )
        assert price_mapping['target_field'] == 'Source Pricing'

class TestPerformanceOptimizations:
    
    def test_chunk_size_calculation(self):
        """Test optimal chunk size calculation"""
        # Small dataset
        chunk_size = ChunkedProcessor.calculate_optimal_chunk_size(500)
        assert chunk_size == 500
        
        # Medium dataset  
        chunk_size = ChunkedProcessor.calculate_optimal_chunk_size(5000)
        assert chunk_size <= 2500
        
        # Large dataset
        chunk_size = ChunkedProcessor.calculate_optimal_chunk_size(100000)
        assert 100 <= chunk_size <= 1000
        
    def test_memory_management(self):
        """Test memory management functionality"""
        manager = MemoryManager()
        
        # Test cleanup triggering
        for i in range(10):
            manager.monitor_and_cleanup()
            
        assert manager.operation_count == 10
        
    @patch('streamlit.cache_data')
    def test_cache_clearing(self, mock_cache):
        """Test cache clearing functionality"""
        manager = MemoryManager()
        manager.monitor_and_cleanup(force=True)
        
        mock_cache.clear.assert_called_once()

class TestExportSystem:
    
    def test_template_loading(self):
        """Test export template loading"""
        wizard = ExportWizard()
        
        assert 'standard_order_entry' in wizard.template_registry
        assert 'pricing_analysis' in wizard.template_registry
        
        template = wizard.template_registry['standard_order_entry']
        assert 'name' in template
        assert 'columns' in template
        assert 'description' in template
        
    def test_data_conversion(self):
        """Test data conversion for export"""
        sample_results = {
            'HBL2E2': [
                {'Whip Length (ft)': '15', 'Source Pricing': '$125.50'},
                {'Whip Length (ft)': '20', 'Source Pricing': '$89.99'}
            ]
        }
        
        wizard = ExportWizard()
        df = wizard._convert_to_dataframe(sample_results)
        
        assert not df.empty
        assert 'Receptacle' in df.columns
        assert 'Whip Length (ft)' in df.columns
        assert len(df) == 2
```

## Deployment Considerations

### Production Deployment

```python
# production_config.py
class ProductionConfig:
    # Performance settings
    MAX_UPLOAD_SIZE = 200 * 1024 * 1024  # 200MB
    MAX_CONCURRENT_USERS = 50
    MEMORY_LIMIT_MB = 2048
    
    # Caching configuration
    CACHE_TTL_SECONDS = 3600
    MAX_CACHE_SIZE = 100
    
    # Error handling
    ENABLE_ERROR_REPORTING = True
    LOG_LEVEL = 'WARNING'
    
    # Security settings
    ENABLE_CORS = False
    ALLOWED_FILE_TYPES = ['.xlsx', '.xls']
    SCAN_UPLOADS_FOR_MALWARE = True

# deployment_utils.py
def configure_for_production():
    """Configure application for production deployment"""
    
    # Set Streamlit configuration
    st.set_page_config(
        page_title="Excel Master Bubble Format Transformer",
        page_icon="📊",
        layout="wide",
        initial_sidebar_state="collapsed",
        menu_items={
            'Get Help': 'https://github.com/username/repo/wiki',
            'Report a bug': 'https://github.com/username/repo/issues',
            'About': 'Excel Master Bubble Format Transformer v2.0'
        }
    )
    
    # Configure caching
    @st.cache_data(ttl=ProductionConfig.CACHE_TTL_SECONDS, 
                   max_entries=ProductionConfig.MAX_CACHE_SIZE)
    def cached_pattern_compilation(patterns):
        return compile_patterns(patterns)
    
    # Configure error handling
    def production_error_handler(func):
        def wrapper(*args, **kwargs):
            try:
                return func(*args, **kwargs)
            except Exception as e:
                if ProductionConfig.ENABLE_ERROR_REPORTING:
                    log_error_to_service(e)
                handle_error_gracefully(e)
        return wrapper
```

This technical guide provides the comprehensive implementation details needed to understand, maintain, and extend the Excel Master Bubble Format Transformer application.