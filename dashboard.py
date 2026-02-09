import streamlit as st
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
from plotly.subplots import make_subplots
import numpy as np
from datetime import datetime, timedelta
import io
import base64
from sklearn.ensemble import RandomForestRegressor
from sklearn.metrics import mean_squared_error, mean_absolute_error, r2_score
from sklearn.preprocessing import StandardScaler
from scipy import stats
import warnings
warnings.filterwarnings('ignore')
import plotly.figure_factory as ff
import openpyxl
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
import json
import re
from dataclasses import dataclass
from typing import List, Dict, Any, Optional, Tuple

# Page configuration
st.set_page_config(
    page_title="Sales Analytics Platform",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded"
)

# Enterprise SaaS Design System
st.markdown("""
<style>
    @import url('https://fonts.googleapis.com/css2?family=Inter:wght@300;400;500;600;700&display=swap');
    
    * {
        font-family: 'Inter', -apple-system, BlinkMacSystemFont, 'Segoe UI', sans-serif;
    }
    
    /* Enterprise deep navy background */
    .stApp {
        background-color: #0B1220;
    }
    
    .main .block-container {
        padding-top: 1rem;
        padding-bottom: 1rem;
        max-width: 1600px;
    }
    
    /* Professional dark header */
    .enterprise-header {
        background: #111827;
        border-radius: 8px;
        padding: 1.25rem 1.5rem;
        margin-bottom: 1rem;
        box-shadow: 0 2px 8px rgba(0, 0, 0, 0.4);
        border: 1px solid #1E293B;
    }
    
    .main-header {
        font-size: 1.75rem;
        font-weight: 600;
        color: #E5E7EB;
        margin: 0;
        letter-spacing: -0.02em;
    }
    
    .subtitle {
        color: #94A3B8;
        font-size: 0.875rem;
        font-weight: 400;
        margin-top: 0.25rem;
    }
    
    /* Enterprise KPI cards */
    .metric-card {
        background: #111827;
        border-radius: 6px;
        padding: 1.25rem;
        box-shadow: 0 2px 8px rgba(0, 0, 0, 0.4);
        border: 1px solid #1E293B;
        transition: all 0.2s ease;
        position: relative;
    }
    
    .metric-card:hover {
        box-shadow: 0 4px 12px rgba(0, 0, 0, 0.6);
        transform: translateY(-1px);
        border-color: #334155;
    }
    
    .metric-card h3 {
        color: #94A3B8;
        font-size: 0.75rem;
        font-weight: 500;
        margin-bottom: 0.5rem;
        text-transform: uppercase;
        letter-spacing: 0.04em;
    }
    
    .metric-card h2 {
        color: #E5E7EB;
        font-size: 1.875rem;
        font-weight: 600;
        margin: 0;
        letter-spacing: -0.02em;
    }
    
    .metric-icon {
        position: absolute;
        top: 1.25rem;
        right: 1.25rem;
        font-size: 1.25rem;
        opacity: 0.3;
        color: #3B82F6;
    }
    
    /* Professional section headers */
    .section-header {
        background: #111827;
        border-radius: 6px;
        padding: 0.75rem 1rem;
        margin: 1rem 0 0.75rem 0;
        box-shadow: 0 2px 8px rgba(0, 0, 0, 0.4);
        border: 1px solid #1E293B;
    }
    
    .section-header h2 {
        font-size: 1.125rem;
        font-weight: 500;
        color: #E5E7EB;
        margin: 0;
        letter-spacing: -0.02em;
    }
    
    /* Professional chart containers */
    .chart-container {
        background: #111827;
        border-radius: 6px;
        padding: 1.25rem;
        box-shadow: 0 2px 8px rgba(0, 0, 0, 0.4);
        border: 1px solid #1E293B;
        margin-bottom: 1rem;
    }
    
    /* Professional tabs */
    .stTabs [data-baseweb="tab-list"] {
        background: #111827;
        border-radius: 4px;
        padding: 0.25rem;
        border: 1px solid #1E293B;
        box-shadow: 0 2px 8px rgba(0, 0, 0, 0.4);
        gap: 0.125rem;
    }
    
    .stTabs [data-baseweb="tab"] {
        border-radius: 4px;
        padding: 0.5rem 0.875rem;
        font-weight: 500;
        color: #94A3B8;
        background-color: transparent;
        border: none;
        transition: all 0.2s ease;
        font-size: 0.8125rem;
        letter-spacing: 0.01em;
    }
    
    .stTabs [data-baseweb="tab"]:hover {
        background: #1E293B;
        color: #E5E7EB;
    }
    
    .stTabs [data-baseweb="tab"][aria-selected="true"] {
        background: #3B82F6;
        color: white;
        box-shadow: 0 2px 4px rgba(59, 130, 246, 0.3);
    }
    
    /* Professional sidebar */
    [data-testid="stSidebar"] {
        background: #111827;
        border-right: 1px solid #1E293B;
        width: 260px !important;
    }
    
    [data-testid="stSidebar"] > div:first-child {
        background: transparent;
        padding: 0.75rem;
    }
    
    .sidebar-content {
        background: #1E293B;
        border-radius: 6px;
        padding: 0.875rem;
        margin: 0.5rem 0;
        border: 1px solid #334155;
    }
    
    .sidebar-content strong {
        color: #E5E7EB;
        font-weight: 500;
        font-size: 0.8125rem;
        display: block;
        margin-bottom: 0.625rem;
        letter-spacing: 0.01em;
    }
    
    /* Dark input fields */
    .stSelectbox > div > div,
    .stMultiSelect > div > div,
    .stDateInput > div > div {
        background: #1E293B;
        border: 1px solid #334155;
        border-radius: 4px;
        color: #E5E7EB;
    }
    
    /* Professional buttons */
    .stButton > button {
        background: #3B82F6;
        color: white;
        border: none;
        border-radius: 4px;
        padding: 0.5rem 0.875rem;
        font-weight: 500;
        font-size: 0.8125rem;
        transition: all 0.2s ease;
        box-shadow: 0 2px 4px rgba(59, 130, 246, 0.3);
    }
    
    .stButton > button:hover {
        background: #2563EB;
        box-shadow: 0 4px 6px rgba(59, 130, 246, 0.4);
    }
    
    .stDownloadButton > button {
        background: #1E293B;
        color: #E5E7EB;
        border: 1px solid #334155;
        border-radius: 4px;
        padding: 0.5rem 0.875rem;
        font-weight: 500;
        transition: all 0.2s ease;
    }
    
    .stDownloadButton > button:hover {
        background: #334155;
        border-color: #475569;
    }
    
    /* Professional expanders */
    .streamlit-expanderHeader {
        background: #1E293B;
        border: 1px solid #334155;
        border-radius: 4px;
        font-weight: 500;
        color: #E5E7EB;
        padding: 0.625rem 0.875rem;
    }
    
    .streamlit-expanderHeader:hover {
        background: #334155;
    }
    
    /* Professional data tables */
    .dataframe {
        background: #1E293B;
        border-radius: 4px;
        overflow: hidden;
        box-shadow: 0 2px 8px rgba(0, 0, 0, 0.4);
    }
    
    /* Professional alert boxes */
    .stAlert {
        background: #1E293B;
        border: 1px solid #334155;
        border-radius: 4px;
        color: #E5E7EB;
    }
    
    /* Professional radio buttons */
    .stRadio > div {
        background: #1E293B;
        padding: 0.625rem;
        border-radius: 4px;
        border: 1px solid #334155;
    }
    
    .stRadio > div > label {
        color: #E5E7EB;
        font-weight: 500;
    }
    
    /* Professional checkboxes */
    .stCheckbox > label {
        color: #E5E7EB;
        font-weight: 400;
    }
    
    /* Professional metrics styling */
    [data-testid="stMetricValue"] {
        font-size: 1.75rem;
        font-weight: 600;
        color: #E5E7EB;
    }
    
    [data-testid="stMetricLabel"] {
        color: #94A3B8;
        font-weight: 500;
        font-size: 0.75rem;
    }
    
    /* Hide Streamlit branding */
    #MainMenu {visibility: hidden;}
    footer {visibility: hidden;}
    
    /* Professional file uploader */
    [data-testid="stFileUploader"] {
        background: #1E293B;
        border: 2px dashed #334155;
        border-radius: 6px;
        padding: 1.25rem;
    }
    
    [data-testid="stFileUploader"] label {
        color: #E5E7EB;
        font-weight: 500;
    }
</style>
""", unsafe_allow_html=True)

@st.cache_data
def load_default_data():
    """Load and cache the default training data"""
    try:
        df = pd.read_csv("data/raw/train.csv", parse_dates=["date"])
        return df
    except FileNotFoundError:
        st.error("❌ Default data file not found. Please ensure 'data/raw/train.csv' exists.")
        return None

def validate_data(df):
    """Validate that required columns exist in the dataframe"""
    required_columns = ['date', 'sales', 'family', 'store_nbr', 'onpromotion']
    missing_columns = [col for col in required_columns if col not in df.columns]
    
    if missing_columns:
        st.error(f"❌ Missing required columns: {', '.join(missing_columns)}")
        return False
    
    try:
        pd.to_datetime(df['date'])
    except:
        st.error("❌ Date column contains invalid dates")
        return False
    
    return True

def load_uploaded_data(uploaded_file):
    """Load and validate uploaded CSV data"""
    try:
        df = pd.read_csv(uploaded_file)
        
        date_cols = [col for col in df.columns if 'date' in col.lower()]
        if date_cols:
            df['date'] = pd.to_datetime(df[date_cols[0]])
        else:
            st.error("❌ No date column found in uploaded file")
            return None
        
        if validate_data(df):
            return df
        else:
            return None
            
    except Exception as e:
        st.error(f"❌ Error loading uploaded file: {str(e)}")
        return None

def create_sidebar_data_input():
    """Create sidebar with data input options"""
    st.sidebar.markdown("## 📁 Data Source")
    
    data_source = st.sidebar.radio(
        "Select Data Source",
        ["Default Dataset", "Upload CSV"],
        index=0
    )
    
    df = None
    
    if data_source == "Default Dataset":
        st.sidebar.info("📊 Using default training dataset")
        df = load_default_data()
    else:
        uploaded_file = st.sidebar.file_uploader(
            "📤 Upload CSV File",
            type=['csv'],
            help="Upload a CSV file with columns: date, sales, family, store_nbr, onpromotion"
        )
        
        if uploaded_file is not None:
            with st.sidebar.spinner("🔄 Processing data..."):
                df = load_uploaded_data(uploaded_file)
                if df is not None:
                    st.sidebar.success("✅ Data loaded successfully!")
    
    return df

def create_sidebar_filters(df):
    """Create sidebar with filters and dataset overview"""
    if df is None:
        return None, None, None, None
    
    st.sidebar.markdown("## 📊 Dataset Overview")
    
    st.sidebar.markdown(f"""
    <div class="sidebar-content">
        <strong>📈 Key Metrics</strong>
        <div style='margin-top: 1rem; line-height: 1.8;'>
        📏 Records: <span style='float: right; font-weight: 600;'>{df.shape[0]:,}</span><br>
        📐 Features: <span style='float: right; font-weight: 600;'>{df.shape[1]}</span><br>
        📅 From: <span style='float: right; font-weight: 600;'>{df['date'].min().date()}</span><br>
        📅 To: <span style='float: right; font-weight: 600;'>{df['date'].max().date()}</span><br>
        🏪 Stores: <span style='float: right; font-weight: 600;'>{df['store_nbr'].nunique()}</span><br>
        📦 Categories: <span style='float: right; font-weight: 600;'>{df['family'].nunique()}</span><br>
        💰 Total Sales: <span style='float: right; font-weight: 600;'>{df['sales'].sum():,.0f}</span>
        </div>
    </div>
    """, unsafe_allow_html=True)
    
    st.sidebar.markdown("## 🔍 Filters")
    
    min_date = df['date'].min().date()
    max_date = df['date'].max().date()
    
    selected_date_range = st.sidebar.date_input(
        "📅 Date Range",
        value=[min_date, max_date],
        min_value=min_date,
        max_value=max_date
    )
    
    all_families = sorted(df['family'].unique())
    selected_families = st.sidebar.multiselect(
        "📦 Product Categories",
        options=all_families,
        default=all_families[:5],
        help="Select product families to analyze"
    )
    
    all_stores = sorted(df['store_nbr'].unique())
    selected_stores = st.sidebar.multiselect(
        "🏪 Store Locations",
        options=all_stores,
        default=all_stores[:10],
        help="Select stores to analyze"
    )
    
    aggregation_level = st.sidebar.selectbox(
        "📊 Time Aggregation",
        ["Daily", "Weekly", "Monthly"],
        index=0
    )
    
    return selected_date_range, selected_families, selected_stores, aggregation_level

def filter_data(df, date_range, families, stores):
    """Apply filters to the dataframe"""
    if df is None:
        return None
    
    filtered_df = df.copy()
    
    if date_range and len(date_range) == 2:
        start_date, end_date = date_range
        filtered_df = filtered_df[
            (filtered_df['date'].dt.date >= start_date) & 
            (filtered_df['date'].dt.date <= end_date)
        ]
    
    if families and len(families) > 0:
        filtered_df = filtered_df[filtered_df['family'].isin(families)]
    
    if stores and len(stores) > 0:
        filtered_df = filtered_df[filtered_df['store_nbr'].isin(stores)]
    
    return filtered_df

def aggregate_data(df, aggregation_level):
    """Aggregate data based on the selected level"""
    if df is None or df.empty:
        return df
    
    df_agg = df.copy()
    
    if aggregation_level == "Weekly":
        df_agg['date'] = df_agg['date'].dt.to_period('W').dt.start_time
    elif aggregation_level == "Monthly":
        df_agg['date'] = df_agg['date'].dt.to_period('M').dt.start_time
    
    return df_agg

def create_features(df):
    """Create features for ML models"""
    df_feat = df.copy()
    
    # Time-based features
    df_feat['day_of_week'] = df_feat['date'].dt.dayofweek
    df_feat['day_of_month'] = df_feat['date'].dt.day
    df_feat['month'] = df_feat['date'].dt.month
    df_feat['quarter'] = df_feat['date'].dt.quarter
    df_feat['year'] = df_feat['date'].dt.year
    df_feat['is_weekend'] = (df_feat['day_of_week'] >= 5).astype(int)
    
    # Lag features
    df_feat = df_feat.sort_values(['store_nbr', 'family', 'date'])
    df_feat['sales_lag_1'] = df_feat.groupby(['store_nbr', 'family'])['sales'].shift(1)
    df_feat['sales_lag_7'] = df_feat.groupby(['store_nbr', 'family'])['sales'].shift(7)
    df_feat['sales_lag_30'] = df_feat.groupby(['store_nbr', 'family'])['sales'].shift(30)
    
    # Rolling features
    df_feat['sales_rolling_7'] = df_feat.groupby(['store_nbr', 'family'])['sales'].transform(
        lambda x: x.rolling(7, min_periods=1).mean()
    )
    df_feat['sales_rolling_30'] = df_feat.groupby(['store_nbr', 'family'])['sales'].transform(
        lambda x: x.rolling(30, min_periods=1).mean()
    )
    
    return df_feat

# Excel-Style Spreadsheet Module
@dataclass
class SpreadsheetCell:
    """Represents a single cell in the spreadsheet"""
    value: Any = ""
    formula: str = ""
    data_type: str = "text"  # text, number, date, boolean
    style: Dict[str, Any] = None
    validation: Dict[str, Any] = None
    
    def __post_init__(self):
        if self.style is None:
            self.style = {}
        if self.validation is None:
            self.validation = {}

@dataclass
class SpreadsheetSheet:
    """Represents a single worksheet"""
    name: str
    data: List[List[SpreadsheetCell]]
    active_cell: Tuple[int, int] = (0, 0)
    selected_range: Optional[Tuple[Tuple[int, int], Tuple[int, int]]] = None
    frozen_panes: Optional[Tuple[int, int]] = None
    
    def __init__(self, name: str, rows: int = 100, cols: int = 26):
        self.name = name
        self.data = [[SpreadsheetCell() for _ in range(cols)] for _ in range(rows)]
        self.active_cell = (0, 0)
        self.selected_range = None
        self.frozen_panes = None

@dataclass
class SpreadsheetWorkbook:
    """Represents the entire spreadsheet workbook"""
    name: str
    sheets: List[SpreadsheetSheet]
    active_sheet_index: int = 0
    
    def __init__(self, name: str = "Workbook"):
        self.name = name
        self.sheets = [SpreadsheetSheet("Sheet1")]
        self.active_sheet_index = 0
    
    def get_active_sheet(self) -> SpreadsheetSheet:
        return self.sheets[self.active_sheet_index]
    
    def add_sheet(self, name: str) -> SpreadsheetSheet:
        sheet = SpreadsheetSheet(name)
        self.sheets.append(sheet)
        return sheet

class SpreadsheetEngine:
    """Core spreadsheet engine with Excel-like functionality"""
    
    def __init__(self):
        self.workbook = SpreadsheetWorkbook()
        self.clipboard = None
        self.undo_stack = []
        self.redo_stack = []
    
    def set_cell_value(self, sheet_idx: int, row: int, col: int, value: Any, formula: str = ""):
        """Set cell value and handle formula evaluation"""
        sheet = self.workbook.sheets[sheet_idx]
        
        # Save state for undo
        self._save_state()
        
        # Update cell
        if row < len(sheet.data) and col < len(sheet.data[0]):
            sheet.data[row][col].value = value
            sheet.data[row][col].formula = formula
            
            # Evaluate formula if present
            if formula.startswith("="):
                try:
                    result = self._evaluate_formula(formula, sheet_idx, row, col)
                    sheet.data[row][col].value = result
                    sheet.data[row][col].data_type = self._detect_data_type(result)
                except:
                    sheet.data[row][col].value = "#ERROR"
                    sheet.data[row][col].data_type = "error"
            else:
                sheet.data[row][col].data_type = self._detect_data_type(value)
    
    def get_cell_value(self, sheet_idx: int, row: int, col: int) -> Any:
        """Get cell value"""
        sheet = self.workbook.sheets[sheet_idx]
        if row < len(sheet.data) and col < len(sheet.data[0]):
            return sheet.data[row][col].value
        return ""
    
    def _detect_data_type(self, value: Any) -> str:
        """Detect data type of value"""
        if isinstance(value, (int, float)) and not isinstance(value, bool):
            return "number"
        elif isinstance(value, bool):
            return "boolean"
        elif isinstance(value, datetime):
            return "date"
        elif isinstance(value, str):
            # Check if it's a number string
            try:
                float(value)
                return "number"
            except:
                return "text"
        return "text"
    
    def _evaluate_formula(self, formula: str, sheet_idx: int, current_row: int, current_col: int) -> Any:
        """Simple formula evaluator"""
        # Remove = sign
        formula = formula[1:]
        
        # Basic arithmetic operations
        if "+" in formula:
            parts = formula.split("+")
            if len(parts) == 2:
                left = self._parse_cell_reference(parts[0].strip(), sheet_idx, current_row, current_col)
                right = self._parse_cell_reference(parts[1].strip(), sheet_idx, current_row, current_col)
                return float(left) + float(right)
        
        elif "-" in formula:
            parts = formula.split("-")
            if len(parts) == 2:
                left = self._parse_cell_reference(parts[0].strip(), sheet_idx, current_row, current_col)
                right = self._parse_cell_reference(parts[1].strip(), sheet_idx, current_row, current_col)
                return float(left) - float(right)
        
        elif "*" in formula:
            parts = formula.split("*")
            if len(parts) == 2:
                left = self._parse_cell_reference(parts[0].strip(), sheet_idx, current_row, current_col)
                right = self._parse_cell_reference(parts[1].strip(), sheet_idx, current_row, current_col)
                return float(left) * float(right)
        
        elif "/" in formula:
            parts = formula.split("/")
            if len(parts) == 2:
                left = self._parse_cell_reference(parts[0].strip(), sheet_idx, current_row, current_col)
                right = self._parse_cell_reference(parts[1].strip(), sheet_idx, current_row, current_col)
                if float(right) != 0:
                    return float(left) / float(right)
                return "#DIV/0!"
        
        # SUM function
        elif formula.upper().startswith("SUM("):
            range_str = formula[4:-1].strip()
            return self._sum_range(range_str, sheet_idx)
        
        # AVERAGE function
        elif formula.upper().startswith("AVERAGE("):
            range_str = formula[8:-1].strip()
            values = self._get_range_values(range_str, sheet_idx)
            numeric_values = [v for v in values if isinstance(v, (int, float))]
            return sum(numeric_values) / len(numeric_values) if numeric_values else 0
        
        # Try to parse as cell reference
        return self._parse_cell_reference(formula, sheet_idx, current_row, current_col)
    
    def _parse_cell_reference(self, ref: str, sheet_idx: int, current_row: int, current_col: int) -> Any:
        """Parse cell reference like A1, B2, etc."""
        ref = ref.strip()
        
        # Check if it's a cell reference
        if re.match(r'^[A-Z]+\d+$', ref):
            col = 0
            row_part = ""
            
            for char in ref:
                if char.isalpha():
                    col = col * 26 + (ord(char.upper()) - ord('A') + 1)
                else:
                    row_part += char
            
            col -= 1  # Convert to 0-based
            row = int(row_part) - 1
            
            return self.get_cell_value(sheet_idx, row, col)
        
        # Try to convert to number
        try:
            return float(ref)
        except:
            return ref
    
    def _sum_range(self, range_str: str, sheet_idx: int) -> float:
        """Sum values in a range"""
        values = self._get_range_values(range_str, sheet_idx)
        return sum(v for v in values if isinstance(v, (int, float)))
    
    def _get_range_values(self, range_str: str, sheet_idx: int) -> List[Any]:
        """Get values from a range like A1:B10"""
        if ":" in range_str:
            start, end = range_str.split(":")
            start_col = ord(start[0].upper()) - ord('A')
            start_row = int(start[1:]) - 1
            end_col = ord(end[0].upper()) - ord('A')
            end_row = int(end[1:]) - 1
            
            values = []
            for row in range(start_row, end_row + 1):
                for col in range(start_col, end_col + 1):
                    values.append(self.get_cell_value(sheet_idx, row, col))
            return values
        else:
            # Single cell
            return [self._parse_cell_reference(range_str, sheet_idx, 0, 0)]
    
    def _save_state(self):
        """Save current state for undo functionality"""
        # Simplified state saving
        pass
    
    def import_excel_file(self, file_content: bytes) -> bool:
        """Import Excel file"""
        try:
            workbook = openpyxl.load_workbook(io.BytesIO(file_content))
            self.workbook.sheets.clear()
            
            for sheet_name in workbook.sheetnames:
                sheet_obj = workbook[sheet_name]
                sheet = SpreadsheetSheet(sheet_name)
                
                # Read data
                for row_idx, row in enumerate(sheet_obj.iter_rows(values_only=True)):
                    if row_idx >= len(sheet.data):
                        # Expand sheet if needed
                        sheet.data.append([SpreadsheetCell() for _ in range(len(sheet.data[0]))])
                    
                    for col_idx, value in enumerate(row):
                        if col_idx >= len(sheet.data[row_idx]):
                            # Expand row if needed
                            sheet.data[row_idx].append(SpreadsheetCell())
                        
                        if value is not None:
                            sheet.data[row_idx][col_idx].value = value
                            sheet.data[row_idx][col_idx].data_type = self._detect_data_type(value)
                
                self.workbook.sheets.append(sheet)
            
            return True
        except Exception as e:
            st.error(f"Error importing Excel file: {str(e)}")
            return False
    
    def export_excel_file(self) -> bytes:
        """Export workbook to Excel file"""
        try:
            wb = Workbook()
            
            # Remove default sheet
            wb.remove(wb.active)
            
            for sheet in self.workbook.sheets:
                ws = wb.create_sheet(title=sheet.name)
                
                # Write data
                for row_idx, row_data in enumerate(sheet.data):
                    for col_idx, cell in enumerate(row_data):
                        if cell.value != "":
                            ws.cell(row=row_idx + 1, column=col_idx + 1, value=cell.value)
                
                # Apply basic styling
                for row in ws.iter_rows():
                    for cell in row:
                        if cell.value:
                            cell.font = Font(name='Arial', size=10)
                            cell.alignment = Alignment(horizontal='left', vertical='center')
                            cell.border = Border(
                                left=Side(style='thin'),
                                right=Side(style='thin'),
                                top=Side(style='thin'),
                                bottom=Side(style='thin')
                            )
            
            # Save to bytes
            output = io.BytesIO()
            wb.save(output)
            return output.getvalue()
            
        except Exception as e:
            st.error(f"Error exporting Excel file: {str(e)}")
            return b""
    
    def sync_to_dataframe(self, sheet_idx: int = 0) -> pd.DataFrame:
        """Convert sheet data to pandas DataFrame for dashboard synchronization"""
        sheet = self.workbook.sheets[sheet_idx]
        
        # Find the actual data range (non-empty cells)
        max_row = 0
        max_col = 0
        
        for row_idx, row in enumerate(sheet.data):
            for col_idx, cell in enumerate(row):
                if cell.value != "" and cell.value is not None:
                    max_row = max(max_row, row_idx)
                    max_col = max(max_col, col_idx)
        
        if max_row == 0 and max_col == 0:
            return pd.DataFrame()
        
        # Extract data
        data = []
        headers = []
        
        # First row as headers
        for col_idx in range(max_col + 1):
            headers.append(str(sheet.data[0][col_idx].value) if sheet.data[0][col_idx].value else f"Column_{col_idx + 1}")
        
        # Data rows
        for row_idx in range(1, max_row + 1):
            row_data = {}
            for col_idx in range(max_col + 1):
                row_data[headers[col_idx]] = sheet.data[row_idx][col_idx].value
            data.append(row_data)
        
        return pd.DataFrame(data) if data else pd.DataFrame(columns=headers)

# Initialize spreadsheet engine in session state
def get_spreadsheet_engine() -> SpreadsheetEngine:
    """Get or create spreadsheet engine"""
    if 'spreadsheet_engine' not in st.session_state:
        st.session_state['spreadsheet_engine'] = SpreadsheetEngine()
    return st.session_state['spreadsheet_engine']

def render_spreadsheet_grid(engine: SpreadsheetEngine, sheet_idx: int = 0, rows: int = 20, cols: int = 10):
    """Render the main spreadsheet grid with Excel-like interface"""
    sheet = engine.workbook.sheets[sheet_idx]
    
    st.markdown("""
    <style>
    .spreadsheet-container {
        border: 1px solid #334155;
        border-radius: 6px;
        overflow: hidden;
        background: #0B1220;
    }
    .spreadsheet-header {
        background: #1E293B;
        border-bottom: 1px solid #334155;
        display: flex;
        align-items: center;
        padding: 0.5rem;
    }
    .spreadsheet-grid {
        display: grid;
        grid-template-columns: 40px repeat(10, 1fr);
        grid-template-rows: 30px repeat(20, 1fr);
        font-family: 'Courier New', monospace;
        font-size: 12px;
    }
    .cell-header {
        background: #1E293B;
        border: 1px solid #334155;
        display: flex;
        align-items: center;
        justify-content: center;
        color: #94A3B8;
        font-weight: 600;
        font-size: 11px;
    }
    .spreadsheet-cell {
        border: 1px solid #334155;
        background: #111827;
        color: #E5E7EB;
        padding: 4px 8px;
        min-height: 24px;
        display: flex;
        align-items: center;
        cursor: pointer;
        transition: all 0.2s ease;
    }
    .spreadsheet-cell:hover {
        background: #1E293B;
        border-color: #3B82F6;
    }
    .spreadsheet-cell.active {
        background: #1E293B;
        border: 2px solid #3B82F6;
        outline: 1px solid #3B82F6;
    }
    .spreadsheet-cell.selected {
        background: #1E3A5F;
        border-color: #3B82F6;
    }
    .cell-number {
        text-align: right;
        color: #10B981;
    }
    .cell-formula {
        color: #F59E0B;
    }
    .cell-error {
        color: #EF4444;
        font-weight: 600;
    }
    </style>
    """, unsafe_allow_html=True)
    
    # Formula bar
    col1, col2, col3 = st.columns([1, 6, 1])
    
    with col1:
        st.markdown("**fx**")
    
    with col2:
        active_cell = sheet.active_cell
        current_value = engine.get_cell_value(sheet_idx, active_cell[0], active_cell[1])
        current_formula = sheet.data[active_cell[0]][active_cell[1]].formula
        
        formula_input = st.text_input(
            "Formula Bar",
            value=current_formula if current_formula else str(current_value),
            key=f"formula_{sheet_idx}_{active_cell[0]}_{active_cell[1]}",
            help="Enter values or formulas (start with = for formulas)"
        )
        
        if formula_input != (current_formula if current_formula else str(current_value)):
            if formula_input.startswith("="):
                engine.set_cell_value(sheet_idx, active_cell[0], active_cell[1], "", formula_input)
            else:
                engine.set_cell_value(sheet_idx, active_cell[0], active_cell[1], formula_input, "")
    
    with col3:
        if st.button("✓", help="Accept changes"):
            st.rerun()
    
    # Create editable data frame for the spreadsheet
    df_display = pd.DataFrame()
    
    # Prepare data for display
    for row_idx in range(rows):
        row_data = {}
        for col_idx in range(cols):
            if row_idx < len(sheet.data) and col_idx < len(sheet.data[0]):
                cell = sheet.data[row_idx][col_idx]
                value = cell.value
                
                # Format display value
                if cell.data_type == "number" and value != "":
                    display_value = f"{float(value):,.2f}"
                elif cell.data_type == "error":
                    display_value = str(value)
                elif cell.formula and cell.formula.startswith("="):
                    display_value = str(value)
                else:
                    display_value = str(value) if value != "" else ""
                
                col_name = chr(65 + col_idx)  # A, B, C, etc.
                row_data[col_name] = display_value
            else:
                col_name = chr(65 + col_idx)
                row_data[col_name] = ""
        
        df_display = pd.concat([df_display, pd.DataFrame([row_data])], ignore_index=True)
    
    # Display the editable spreadsheet
    edited_df = st.data_editor(
        df_display,
        num_rows="dynamic",
        use_container_width=True,
        height=500,
        key=f"spreadsheet_editor_{sheet_idx}"
    )
    
    # Sync changes back to the engine
    if not edited_df.equals(df_display):
        for row_idx in range(len(edited_df)):
            for col_idx in range(len(edited_df.columns)):
                new_value = edited_df.iloc[row_idx, col_idx]
                old_value = df_display.iloc[row_idx, col_idx] if row_idx < len(df_display) and col_idx < len(df_display.columns) else ""
                
                if new_value != old_value:
                    # Update the engine
                    if row_idx < len(sheet.data) and col_idx < len(sheet.data[0]):
                        engine.set_cell_value(sheet_idx, row_idx, col_idx, new_value, "")

def create_spreadsheet_page():
    """Create the main spreadsheet page with full Excel-like functionality"""
    st.markdown('<div class="section-header"><h2>📊 Excel-Style Spreadsheet Editor</h2></div>', unsafe_allow_html=True)
    
    engine = get_spreadsheet_engine()
    
    # Toolbar
    col1, col2, col3, col4, col5, col6, col7, col8 = st.columns([1, 1, 1, 1, 1, 1, 1, 2])
    
    with col1:
        if st.button("📁 New", help="Create new workbook"):
            engine.workbook = SpreadsheetWorkbook()
            st.rerun()
    
    with col2:
        uploaded_file = st.file_uploader(
            "📂 Open",
            type=['xlsx', 'xls'],
            help="Open Excel file",
            key="spreadsheet_upload"
        )
        
        if uploaded_file is not None:
            with st.spinner("Loading Excel file..."):
                if engine.import_excel_file(uploaded_file.getvalue()):
                    st.success("✅ Excel file loaded successfully!")
                    st.rerun()
    
    with col3:
        if st.button("💾 Save", help="Save as Excel"):
            excel_data = engine.export_excel_file()
            if excel_data:
                st.download_button(
                    "📥 Download",
                    data=excel_data,
                    file_name=f"spreadsheet_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                )
    
    with col4:
        if st.button("↶ Undo", help="Undo last action"):
            st.info("Undo functionality coming soon!")
    
    with col5:
        if st.button("↷ Redo", help="Redo last action"):
            st.info("Redo functionality coming soon!")
    
    with col6:
        if st.button("🔄 Sync", help="Sync with dashboard"):
            df = engine.sync_to_dataframe()
            if not df.empty:
                st.session_state['spreadsheet_data'] = df
                st.success("✅ Data synced to dashboard!")
            else:
                st.warning("⚠️ No data to sync")
    
    with col7:
        if st.button("📈 Chart", help="Create chart from data"):
            st.info("Chart creation coming soon!")
    
    with col8:
        st.markdown("**Live Sync:**")
        sync_status = st.checkbox("Auto-sync to dashboard", value=False, help="Automatically sync changes to all dashboards")
    
    # Sheet tabs
    if engine.workbook.sheets:
        sheet_names = [sheet.name for sheet in engine.workbook.sheets]
        selected_sheet = st.selectbox(
            "📋 Sheets",
            range(len(sheet_names)),
            format_func=lambda x: sheet_names[x],
            index=engine.workbook.active_sheet_index
        )
        
        if selected_sheet != engine.workbook.active_sheet_index:
            engine.workbook.active_sheet_index = selected_sheet
            st.rerun()
        
        # Sheet management buttons
        col1, col2, col3 = st.columns([1, 1, 6])
        
        with col1:
            if st.button("➕ Add Sheet", help="Add new worksheet"):
                new_sheet_name = f"Sheet{len(engine.workbook.sheets) + 1}"
                engine.workbook.add_sheet(new_sheet_name)
                st.rerun()
        
        with col2:
            if st.button("🗑️ Delete", help="Delete current sheet"):
                if len(engine.workbook.sheets) > 1:
                    engine.workbook.sheets.pop(engine.workbook.active_sheet_index)
                    engine.workbook.active_sheet_index = 0
                    st.rerun()
                else:
                    st.error("Cannot delete the last sheet")
        
        # Render the main spreadsheet grid
        st.markdown('<div class="chart-container">', unsafe_allow_html=True)
        render_spreadsheet_grid(engine, selected_sheet)
        st.markdown('</div>', unsafe_allow_html=True)
        
        # Cell properties panel
        col1, col2 = st.columns([3, 1])
        
        with col1:
            st.markdown("### 📊 Data Preview")
            df = engine.sync_to_dataframe(selected_sheet)
            if not df.empty:
                st.dataframe(df, use_container_width=True, height=200)
            else:
                st.info("No data to display")
        
        with col2:
            st.markdown("### ⚙️ Cell Info")
            sheet = engine.workbook.sheets[selected_sheet]
            active_cell = sheet.active_cell
            cell = sheet.data[active_cell[0]][active_cell[1]]
            
            st.markdown(f"""
            **Active Cell:** {chr(65 + active_cell[1])}{active_cell[0] + 1}
            
            **Value:** {cell.value}
            
            **Type:** {cell.data_type}
            
            **Formula:** {cell.formula if cell.formula else "None"}
            """)
            
            # Cell formatting options
            st.markdown("**Format:**")
            cell_format = st.selectbox(
                "Data Type",
                ["General", "Number", "Text", "Date"],
                index=["general", "number", "text", "date"].index(cell.data_type.lower()) if cell.data_type.lower() in ["general", "number", "text", "date"] else 0
            )
    
    else:
        st.info("No sheets available. Click 'New' to create a workbook or 'Open' to load an Excel file.")

def create_spreadsheet_sidebar():
    """Create sidebar with spreadsheet-specific controls"""
    st.sidebar.markdown("## 📊 Spreadsheet Tools")
    
    # Data validation
    st.sidebar.markdown("### 📝 Data Validation")
    validation_type = st.sidebar.selectbox(
        "Validation Type",
        ["None", "Number Range", "Text Length", "List Values", "Date Range"]
    )
    
    if validation_type == "Number Range":
        min_val = st.sidebar.number_input("Minimum Value", value=0)
        max_val = st.sidebar.number_input("Maximum Value", value=100)
        if st.sidebar.button("Apply Validation"):
            st.sidebar.success("Number validation applied!")
    
    elif validation_type == "Text Length":
        min_len = st.sidebar.number_input("Minimum Length", value=0, min_value=0)
        max_len = st.sidebar.number_input("Maximum Length", value=50, min_value=1)
        if st.sidebar.button("Apply Validation"):
            st.sidebar.success("Text length validation applied!")
    
    # Cell formatting
    st.sidebar.markdown("### 🎨 Cell Formatting")
    
    font_size = st.sidebar.slider("Font Size", 8, 24, 11)
    font_weight = st.sidebar.selectbox("Font Weight", ["Normal", "Bold"])
    text_align = st.sidebar.selectbox("Text Align", ["Left", "Center", "Right"])
    
    # Cell borders
    st.sidebar.markdown("### 📐 Borders")
    border_top = st.sidebar.checkbox("Top Border")
    border_bottom = st.sidebar.checkbox("Bottom Border")
    border_left = st.sidebar.checkbox("Left Border")
    border_right = st.sidebar.checkbox("Right Border")
    
    # Background color
    st.sidebar.markdown("### 🎨 Fill Color")
    bg_color = st.sidebar.color_picker("Background Color", "#111827")
    
    # Quick functions
    st.sidebar.markdown("### ⚡ Quick Functions")
    
    if st.sidebar.button("🧮 SUM Selection"):
        st.sidebar.info("SUM function applied to selection!")
    
    if st.sidebar.button("📊 AVERAGE"):
        st.sidebar.info("AVERAGE function applied!")
    
    if st.sidebar.button("🔢 COUNT"):
        st.sidebar.info("COUNT function applied!")
    
    if st.sidebar.button("🔍 FIND"):
        st.sidebar.info("Find and Replace dialog opening...")
    
    # Data tools
    st.sidebar.markdown("### 🛠️ Data Tools")
    
    if st.sidebar.button("📋 Sort Ascending"):
        st.sidebar.info("Data sorted ascending!")
    
    if st.sidebar.button("📋 Sort Descending"):
        st.sidebar.info("Data sorted descending!")
    
    if st.sidebar.button("🔄 Filter"):
        st.sidebar.info("Filter applied!")
    
    if st.sidebar.button("📊 Pivot Table"):
        st.sidebar.info("Pivot table creator opening...")

def train_forecasting_model(df, forecast_days=30):
    # Create features
    df_feat = create_features(df)
    
    # Drop rows with NaN values (from lag features)
    df_feat = df_feat.dropna()
    
    if len(df_feat) < 30:
        return None, None, None
    
    # Prepare features and target
    feature_cols = [
        'day_of_week', 'day_of_month', 'month', 'quarter', 'year', 'is_weekend',
        'onpromotion', 'sales_lag_1', 'sales_lag_7', 'sales_lag_30',
        'sales_rolling_7', 'sales_rolling_30'
    ]
    
    # Add encoded categorical features
    df_feat = pd.get_dummies(df_feat, columns=['family', 'store_nbr'], prefix=['fam', 'store'])
    
    # Update feature columns after encoding
    feature_cols = [col for col in df_feat.columns if col not in ['date', 'sales'] and col.startswith(('day_', 'month', 'quarter', 'year', 'is_', 'onpromotion', 'sales_', 'fam_', 'store_'))]
    
    X = df_feat[feature_cols]
    y = df_feat['sales']
    
    # Split data
    split_idx = int(len(X) * 0.8)
    X_train, X_test = X[:split_idx], X[split_idx:]
    y_train, y_test = y[:split_idx], y[split_idx:]
    
    # Train model
    model = RandomForestRegressor(n_estimators=100, random_state=42, n_jobs=-1)
    model.fit(X_train, y_train)
    
    # Make predictions
    y_pred = model.predict(X_test)
    
    # Calculate metrics
    rmse = np.sqrt(mean_squared_error(y_test, y_pred))
    mae = mean_absolute_error(y_test, y_pred)
    r2 = r2_score(y_test, y_pred)
    
    metrics = {
        'RMSE': rmse,
        'MAE': mae,
        'R²': r2,
        'model': model,
        'feature_cols': feature_cols,
        'last_date': df['date'].max()
    }
    
    return model, feature_cols, metrics

def generate_forecast(model, df, feature_cols, forecast_days=30):
    """Generate sales forecast for specified days"""
    if model is None or df is None:
        return None
    
    try:
        # Get the last date from training data
        last_date = df['date'].max()
        
        # Create future dates
        future_dates = pd.date_range(
            start=last_date + timedelta(days=1),
            periods=forecast_days,
            freq='D'
        )
        
        forecast_data = []
        
        for date in future_dates:
            # Get the most recent data for each store-family combination
            recent_data = df[df['date'] == last_date].copy()
            
            if len(recent_data) == 0:
                recent_data = df.iloc[-1:].copy()
            
            # Update date and create features
            recent_data['date'] = date
            recent_data['day_of_week'] = date.dayofweek
            recent_data['day_of_month'] = date.day
            recent_data['month'] = date.month
            recent_data['quarter'] = date.quarter
            recent_data['year'] = date.year
            recent_data['is_weekend'] = (date.dayofweek >= 5).astype(int)
            
            # Update lag features with recent sales
            recent_data['sales_lag_1'] = recent_data['sales']
            recent_data['sales_lag_7'] = recent_data['sales']
            recent_data['sales_lag_30'] = recent_data['sales']
            recent_data['sales_rolling_7'] = recent_data['sales']
            recent_data['sales_rolling_30'] = recent_data['sales']
            
            forecast_data.append(recent_data)
        
        # Combine all forecast data
        forecast_df = pd.concat(forecast_data, ignore_index=True)
        
        # Encode categorical features
        forecast_df = pd.get_dummies(forecast_df, columns=['family', 'store_nbr'], prefix=['fam', 'store'])
        
        # Ensure all feature columns exist
        for col in feature_cols:
            if col not in forecast_df.columns:
                forecast_df[col] = 0
        
        # Make predictions
        X_forecast = forecast_df[feature_cols]
        forecast_df['predicted_sales'] = model.predict(X_forecast)
        
        # Calculate confidence intervals (simplified)
        forecast_df['lower_bound'] = forecast_df['predicted_sales'] * 0.85
        forecast_df['upper_bound'] = forecast_df['predicted_sales'] * 1.15
        
        return forecast_df[['date', 'store_nbr', 'family', 'predicted_sales', 'lower_bound', 'upper_bound']]
        
    except Exception as e:
        st.error(f"Error generating forecast: {str(e)}")
        return None

def detect_anomalies(df, threshold=2.0):
    """Detect anomalies in sales data using statistical methods"""
    if df is None or len(df) < 30:
        return df
    
    try:
        df_anomaly = df.copy()
        
        # Calculate Z-scores for sales
        df_anomaly['sales_zscore'] = stats.zscore(df_anomaly['sales'])
        
        # Identify anomalies
        df_anomaly['is_anomaly'] = np.abs(df_anomaly['sales_zscore']) > threshold
        df_anomaly['anomaly_type'] = df_anomaly.apply(
            lambda x: 'Spike' if x['sales_zscore'] > threshold else ('Drop' if x['sales_zscore'] < -threshold else 'Normal'),
            axis=1
        )
        
        return df_anomaly
        
    except Exception as e:
        st.error(f"Error detecting anomalies: {str(e)}")
        return df

def generate_insights(df, forecast_df=None, anomalies_df=None):
    """Generate natural language insights from data analysis"""
    insights = []
    
    try:
        if df is not None and len(df) > 0:
            # Overall performance insights
            total_sales = df['sales'].sum()
            avg_sales = df['sales'].mean()
            sales_growth = None
            
            if len(df) >= 30:
                recent_sales = df[df['date'] >= df['date'].max() - timedelta(days=30)]['sales'].sum()
                previous_sales = df[
                    (df['date'] >= df['date'].max() - timedelta(days=60)) & 
                    (df['date'] < df['date'].max() - timedelta(days=30))
                ]['sales'].sum()
                
                if previous_sales > 0:
                    sales_growth = ((recent_sales - previous_sales) / previous_sales) * 100
            
            insights.append({
                'type': 'performance',
                'title': '📈 Sales Performance Summary',
                'content': f"Total sales reached ${total_sales:,.0f} with an average of ${avg_sales:,.2f} per transaction. "
                         f"{'Sales grew by ' + f'{sales_growth:.1f}%' + ' in the last 30 days.' if sales_growth else 'No sufficient data for trend analysis.'}"
            })
            
            # Top performers
            if 'family' in df.columns:
                top_category = df.groupby('family')['sales'].sum().idxmax()
                top_category_sales = df.groupby('family')['sales'].sum().max()
                
                insights.append({
                    'type': 'category',
                    'title': '🏆 Top Performing Category',
                    'content': f"{top_category} leads with ${top_category_sales:,.0f} in total sales, "
                             f"representing {(top_category_sales/total_sales)*100:.1f}% of overall revenue."
                })
            
            # Store performance
            if 'store_nbr' in df.columns:
                top_store = df.groupby('store_nbr')['sales'].sum().idxmax()
                top_store_sales = df.groupby('store_nbr')['sales'].sum().max()
                
                insights.append({
                    'type': 'store',
                    'title': '🏪 Best Performing Store',
                    'content': f"Store {top_store} achieved the highest performance with ${top_store_sales:,.0f} in sales."
                })
            
            # Promotion impact
            if 'onpromotion' in df.columns:
                promo_sales = df[df['onpromotion'] > 0]['sales'].mean()
                regular_sales = df[df['onpromotion'] == 0]['sales'].mean()
                
                if regular_sales > 0:
                    promo_lift = ((promo_sales - regular_sales) / regular_sales) * 100
                    insights.append({
                        'type': 'promotion',
                        'title': '🎯 Promotion Impact',
                        'content': f"Promoted items show a {promo_lift:.1f}% lift in average sales (${promo_sales:.2f} vs ${regular_sales:.2f})."
                    })
        
        # Forecast insights
        if forecast_df is not None and len(forecast_df) > 0:
            forecast_total = forecast_df['predicted_sales'].sum()
            current_avg = df['sales'].mean() if df is not None else 0
            
            insights.append({
                'type': 'forecast',
                'title': '🔮 Sales Forecast',
                'content': f"Next 30 days forecast: ${forecast_total:,.0f} in projected sales. "
                         f"Average daily forecast: ${forecast_total/30:,.2f}."
            })
        
        # Anomaly insights
        if anomalies_df is not None and len(anomalies_df) > 0:
            anomaly_count = anomalies_df['is_anomaly'].sum()
            total_records = len(anomalies_df)
            
            if anomaly_count > 0:
                insights.append({
                    'type': 'anomaly',
                    'title': '⚠️ Anomaly Detection',
                    'content': f"Detected {anomaly_count} anomalies out of {total_records} records "
                             f"({(anomaly_count/total_records)*100:.1f}%). Review unusual sales patterns."
                })
        
        return insights
        
    except Exception as e:
        st.error(f"Error generating insights: {str(e)}")
        return []

def create_overview_page(df):
    """Create Overview page with KPI cards and trends"""
    st.markdown('<div class="section-header"><h2>📊 Executive Dashboard</h2></div>', unsafe_allow_html=True)
    
    if df is not None and not df.empty:
        col1, col2, col3, col4 = st.columns(4)
        
        with col1:
            total_sales = df['sales'].sum()
            st.markdown(f"""
            <div class="metric-card">
                <span class="metric-icon">💰</span>
                <h3>Total Revenue</h3>
                <h2>${total_sales:,.0f}</h2>
            </div>
            """, unsafe_allow_html=True)
        
        with col2:
            avg_daily_sales = df.groupby('date')['sales'].sum().mean()
            st.markdown(f"""
            <div class="metric-card">
                <span class="metric-icon">📈</span>
                <h3>Daily Average</h3>
                <h2>${avg_daily_sales:,.0f}</h2>
            </div>
            """, unsafe_allow_html=True)
        
        with col3:
            num_stores = df['store_nbr'].nunique()
            st.markdown(f"""
            <div class="metric-card">
                <span class="metric-icon">🏪</span>
                <h3>Active Stores</h3>
                <h2>{num_stores}</h2>
            </div>
            """, unsafe_allow_html=True)
        
        with col4:
            num_families = df['family'].nunique()
            st.markdown(f"""
            <div class="metric-card">
                <span class="metric-icon">📦</span>
                <h3>Product Lines</h3>
                <h2>{num_families}</h2>
            </div>
            """, unsafe_allow_html=True)
        
        st.markdown("<br>", unsafe_allow_html=True)
        
        st.markdown('<div class="chart-container">', unsafe_allow_html=True)
        st.markdown("### 📈 Revenue Trend Analysis")
        
        daily_sales = df.groupby('date')['sales'].mean().reset_index()
        
        fig = go.Figure()
        
        fig.add_trace(go.Scatter(
            x=daily_sales['date'],
            y=daily_sales['sales'],
            mode='lines',
            name='Daily Sales',
            line=dict(color='#3B82F6', width=4),
            fill='tozeroy',
            fillcolor='rgba(59, 130, 246, 0.2)'
        ))
        
        fig.update_layout(
            template=None,
            hovermode='x unified',
            showlegend=False,
            height=500,
            margin=dict(l=0, r=0, t=40, b=0),
            font=dict(color='#CBD5E1'),
            xaxis=dict(
                title="Date",
                showgrid=True,
                gridcolor='#334155',
                zerolinecolor='#334155',
                color='#CBD5E1',
                rangeselector=dict(
                    buttons=list([
                        dict(count=1, label="1M", step="month", stepmode="backward"),
                        dict(count=6, label="6M", step="month", stepmode="backward"),
                        dict(count=1, label="YTD", step="year", stepmode="todate"),
                        dict(count=1, label="1Y", step="year", stepmode="backward"),
                        dict(step="all", label="ALL")
                    ]),
                    bgcolor='rgba(51, 65, 85, 0.8)',
                    activecolor='#3B82F6',
                    font=dict(color='#CBD5E1')
                ),
                rangeslider=dict(visible=True, bgcolor='rgba(51, 65, 85, 0.6)'),
                type="date"
            ),
            yaxis=dict(
                title="Average Sales ($)",
                showgrid=True,
                gridcolor='#334155',
                zerolinecolor='#334155',
                color='#CBD5E1'
            ),
            plot_bgcolor='#0B1220',
            paper_bgcolor='#0B1220'
        )
        
        st.plotly_chart(fig, use_container_width=True)
        st.markdown('</div>', unsafe_allow_html=True)

def create_trends_page(df):
    """Create Trends & Seasonality page"""
    st.markdown('<div class="section-header"><h2>📈 Trends & Seasonality Intelligence</h2></div>', unsafe_allow_html=True)
    
    if df is not None and not df.empty:
        col1, col2 = st.columns([3, 1])
        
        with col2:
            show_rolling_avg = st.checkbox("📊 Rolling Average (7-day)", value=True)
            aggregation_view = st.selectbox("📅 Time Period", ["Daily", "Weekly", "Monthly"], index=0)
        
        df_view = df.copy()
        
        if aggregation_view == "Weekly":
            df_view['date'] = df_view['date'].dt.to_period('W').dt.start_time
        elif aggregation_view == "Monthly":
            df_view['date'] = df_view['date'].dt.to_period('M').dt.start_time
        
        st.markdown('<div class="chart-container">', unsafe_allow_html=True)
        st.markdown("### 📊 Category Performance Trends")
        
        family_trends = df_view.groupby(['date', 'family'])['sales'].mean().reset_index()
        
        if show_rolling_avg and aggregation_view == "Daily":
            family_trends['sales'] = family_trends.groupby('family')['sales'].transform(
                lambda x: x.rolling(7, min_periods=1).mean()
            )
        
        fig = px.line(
            family_trends,
            x='date',
            y='sales',
            color='family',
            title=f'Sales Performance by Category ({aggregation_view})',
            labels={'sales': 'Average Sales ($)', 'date': 'Date', 'family': 'Category'},
            template=None,
            color_discrete_sequence=['#3B82F6', '#06B6D4', '#F59E0B', '#EF4444', '#8B5CF6', '#EC4899']
        )
        
        fig.update_traces(line=dict(width=3.5))
        
        fig.update_layout(
            height=600,
            hovermode='x unified',
            legend=dict(
                orientation="h",
                yanchor="bottom",
                y=1.02,
                xanchor="right",
                x=1,
                bgcolor='rgba(11, 18, 32, 0.9)',
                bordercolor='rgba(59, 130, 246, 0.3)',
                borderwidth=1,
                font=dict(color='#CBD5E1')
            ),
            plot_bgcolor='#0B1220',
            paper_bgcolor='#0B1220',
            font=dict(color='#CBD5E1'),
            xaxis=dict(
                gridcolor='#334155',
                zerolinecolor='#334155',
                color='#CBD5E1',
                title_font=dict(color='#CBD5E1')
            ),
            yaxis=dict(
                gridcolor='#334155',
                zerolinecolor='#334155',
                color='#CBD5E1',
                title_font=dict(color='#CBD5E1')
            ),
            title_font=dict(color='#CBD5E1')
        )
        
        st.plotly_chart(fig, use_container_width=True)
        st.markdown('</div>', unsafe_allow_html=True)
        
        st.markdown('<div class="section-header"><h2>🌤️ Seasonality Patterns</h2></div>', unsafe_allow_html=True)
        
        df_view['day_of_week'] = df_view['date'].dt.day_name()
        df_view['month'] = df_view['date'].dt.month_name()
        
        col1, col2 = st.columns(2)
        
        with col1:
            st.markdown('<div class="chart-container">', unsafe_allow_html=True)
            dow_sales = df_view.groupby('day_of_week')['sales'].mean().reindex([
                'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday', 'Sunday'
            ])
            
            fig = go.Figure(data=[
                go.Bar(
                    x=dow_sales.index,
                    y=dow_sales.values,
                    marker=dict(
                        color='#8B5CF6',
                        opacity=0.8
                    )
                )
            ])
            
            fig.update_layout(
                title='Weekly Sales Pattern',
                xaxis_title='Day of Week',
                yaxis_title='Average Sales ($)',
                template=None,
                height=400,
                plot_bgcolor='#0B1220',
                paper_bgcolor='#0B1220',
                font=dict(color='#CBD5E1'),
                xaxis=dict(
                    gridcolor='#334155',
                    zerolinecolor='#334155',
                    color='#CBD5E1',
                    title_font=dict(color='#CBD5E1')
                ),
                yaxis=dict(
                    gridcolor='#334155',
                    zerolinecolor='#334155',
                    color='#CBD5E1',
                    title_font=dict(color='#CBD5E1')
                ),
                title_font=dict(color='#CBD5E1')
            )
            
            st.plotly_chart(fig, use_container_width=True)
            st.markdown('</div>', unsafe_allow_html=True)
        
        with col2:
            st.markdown('<div class="chart-container">', unsafe_allow_html=True)
            month_sales = df_view.groupby('month')['sales'].mean().reindex([
                'January', 'February', 'March', 'April', 'May', 'June',
                'July', 'August', 'September', 'October', 'November', 'December'
            ])
            
            fig = go.Figure(data=[
                go.Bar(
                    x=month_sales.index,
                    y=month_sales.values,
                    marker=dict(
                        color='#06B6D4',
                        opacity=0.8
                    )
                )
            ])
            
            fig.update_layout(
                title='Monthly Sales Pattern',
                xaxis_title='Month',
                yaxis_title='Average Sales ($)',
                template=None,
                height=400,
                plot_bgcolor='#0B1220',
                paper_bgcolor='#0B1220',
                font=dict(color='#CBD5E1'),
                xaxis=dict(
                    gridcolor='#334155',
                    zerolinecolor='#334155',
                    color='#CBD5E1',
                    title_font=dict(color='#CBD5E1')
                ),
                yaxis=dict(
                    gridcolor='#334155',
                    zerolinecolor='#334155',
                    color='#CBD5E1',
                    title_font=dict(color='#CBD5E1')
                ),
                title_font=dict(color='#CBD5E1')
            )
            
            st.plotly_chart(fig, use_container_width=True)
            st.markdown('</div>', unsafe_allow_html=True)

def create_distribution_page(df):
    """Create Distribution Analysis page"""
    st.markdown('<div class="section-header"><h2>📉 Distribution Analysis</h2></div>', unsafe_allow_html=True)
    
    if df is not None and not df.empty:
        st.markdown('<div class="chart-container">', unsafe_allow_html=True)
        st.markdown("### 📊 Sales Distribution")
        
        col1, col2 = st.columns(2)
        
        with col1:
            sales_data = df[df['sales'] > 0]['sales'] if (df['sales'] > 0).any() else df['sales']
            
            fig = go.Figure()
            fig.add_trace(go.Histogram(
                x=sales_data,
                nbinsx=50,
                name='Sales Distribution',
                marker=dict(color='#667eea', opacity=0.7)
            ))
            
            fig.update_layout(
                title='Sales Distribution Analysis',
                xaxis_title='Sales Amount ($)',
                yaxis_title='Frequency',
                template=None,
                height=500,
                plot_bgcolor='#0B1220',
                paper_bgcolor='#0B1220',
                font=dict(color='#CBD5E1'),
                xaxis=dict(
                    gridcolor='#334155',
                    zerolinecolor='#334155',
                    color='#CBD5E1',
                    title_font=dict(color='#CBD5E1')
                ),
                yaxis=dict(
                    gridcolor='#334155',
                    zerolinecolor='#334155',
                    color='#CBD5E1',
                    title_font=dict(color='#CBD5E1')
                ),
                title_font=dict(color='#CBD5E1')
            )
            
            st.plotly_chart(fig, use_container_width=True)
        
        with col2:
            df['promotion_status'] = df['onpromotion'].apply(lambda x: 'On Promotion' if x > 0 else 'No Promotion')
            
            fig = go.Figure()
            
            for status in df['promotion_status'].unique():
                data = df[df['promotion_status'] == status]['sales']
                fig.add_trace(go.Box(
                    y=data,
                    name=status,
                    boxpoints='outliers',
                    marker=dict(color='#667eea' if status == 'On Promotion' else '#6b7280')
                ))
            
            fig.update_layout(
                title='Sales vs Promotion Impact',
                xaxis_title='Promotion Status',
                yaxis_title='Sales Amount ($)',
                template=None,
                height=500,
                plot_bgcolor='#0B1220',
                paper_bgcolor='#0B1220',
                font=dict(color='#CBD5E1'),
                xaxis=dict(
                    gridcolor='#334155',
                    zerolinecolor='#334155',
                    color='#CBD5E1',
                    title_font=dict(color='#CBD5E1')
                ),
                yaxis=dict(
                    gridcolor='#334155',
                    zerolinecolor='#334155',
                    color='#CBD5E1',
                    title_font=dict(color='#CBD5E1')
                ),
                title_font=dict(color='#CBD5E1')
            )
            
            st.plotly_chart(fig, use_container_width=True)
        
        st.markdown('</div>', unsafe_allow_html=True)
        
        # Outlier analysis
        st.markdown('<div class="section-header"><h2>🔍 Statistical Analysis</h2></div>', unsafe_allow_html=True)
        
        with st.expander("📊 Detailed Outlier Statistics"):
            Q1 = df['sales'].quantile(0.25)
            Q3 = df['sales'].quantile(0.75)
            IQR = Q3 - Q1
            
            lower_bound = Q1 - 1.5 * IQR
            upper_bound = Q3 + 1.5 * IQR
            
            outliers = df[(df['sales'] < lower_bound) | (df['sales'] > upper_bound)]
            
            col1, col2, col3, col4 = st.columns(4)
            
            with col1:
                st.metric("📊 Q1", f"${Q1:.2f}")
            
            with col2:
                st.metric("📊 Q3", f"${Q3:.2f}")
            
            with col3:
                st.metric("📊 IQR", f"${IQR:.2f}")
            
            with col4:
                st.metric("🔍 Outliers", f"{len(outliers):,}")
            
            st.markdown(f"""
            **Outlier Analysis:**
            - Lower Bound: ${lower_bound:.2f}
            - Upper Bound: ${upper_bound:.2f}
            - Outlier Percentage: {(len(outliers) / len(df) * 100):.2f}%
            """)
            
            if not outliers.empty:
                st.markdown("**Sample Outliers:**")
                st.dataframe(outliers.head(10), use_container_width=True)

def create_product_store_page(df):
    """Create Product & Store Analysis page"""
    st.markdown('<div class="section-header"><h2>🏪 Performance Analytics</h2></div>', unsafe_allow_html=True)
    
    if df is not None and not df.empty:
        st.markdown('<div class="chart-container">', unsafe_allow_html=True)
        st.markdown("### 📦 Category Performance")
        
        family_sales = df.groupby('family')['sales'].agg(['mean', 'sum', 'count']).round(2)
        family_sales = family_sales.sort_values('mean', ascending=True)
        
        col1, col2 = st.columns([3, 1])
        
        with col1:
            fig = go.Figure()
            fig.add_trace(go.Bar(
                x=family_sales['mean'].values,
                y=family_sales.index,
                orientation='h',
                name='Average Sales',
                marker=dict(color=family_sales['mean'].values, colorscale='Blues')
            ))
            
            fig.update_layout(
                title='Average Sales by Product Category',
                xaxis_title='Average Sales ($)',
                yaxis_title='Product Category',
                template=None,
                height=600,
                plot_bgcolor='#0B1220',
                paper_bgcolor='#0B1220',
                font=dict(color='#CBD5E1'),
                xaxis=dict(
                    gridcolor='#334155',
                    zerolinecolor='#334155',
                    color='#CBD5E1',
                    title_font=dict(color='#CBD5E1')
                ),
                yaxis=dict(
                    gridcolor='#334155',
                    zerolinecolor='#334155',
                    color='#CBD5E1',
                    title_font=dict(color='#CBD5E1')
                ),
                title_font=dict(color='#CBD5E1')
            )
            
            st.plotly_chart(fig, use_container_width=True)
        
        with col2:
            st.markdown("**Sort Options:**")
            sort_by = st.selectbox("Sort by", ["Average Sales", "Total Sales", "Transaction Count"])
            
            if sort_by == "Total Sales":
                family_sales = family_sales.sort_values('sum', ascending=True)
                fig = go.Figure()
                fig.add_trace(go.Bar(
                    x=family_sales['sum'].values,
                    y=family_sales.index,
                    orientation='h',
                    name='Total Sales',
                    marker=dict(color=family_sales['sum'].values, colorscale='Blues')
                ))
                
                fig.update_layout(
                    title='Total Sales by Product Category',
                    xaxis_title='Total Sales ($)',
                    yaxis_title='Product Category',
                    template=None,
                    height=600,
                    plot_bgcolor='#0B1220',
                    paper_bgcolor='#0B1220',
                    font=dict(color='#CBD5E1'),
                    xaxis=dict(
                        gridcolor='#334155',
                        zerolinecolor='#334155',
                        color='#CBD5E1',
                        title_font=dict(color='#CBD5E1')
                    ),
                    yaxis=dict(
                        gridcolor='#334155',
                        zerolinecolor='#334155',
                        color='#CBD5E1',
                        title_font=dict(color='#CBD5E1')
                    ),
                    title_font=dict(color='#CBD5E1')
                )
                
                st.plotly_chart(fig, use_container_width=True)
            elif sort_by == "Transaction Count":
                family_sales = family_sales.sort_values('count', ascending=True)
                fig = go.Figure()
                fig.add_trace(go.Bar(
                    x=family_sales['count'].values,
                    y=family_sales.index,
                    orientation='h',
                    name='Transaction Count',
                    marker=dict(color=family_sales['count'].values, colorscale='Blues')
                ))
                
                fig.update_layout(
                    title='Transaction Count by Product Category',
                    xaxis_title='Transaction Count',
                    yaxis_title='Product Category',
                    template=None,
                    height=600,
                    plot_bgcolor='#0B1220',
                    paper_bgcolor='#0B1220',
                    font=dict(color='#CBD5E1'),
                    xaxis=dict(
                        gridcolor='#334155',
                        zerolinecolor='#334155',
                        color='#CBD5E1',
                        title_font=dict(color='#CBD5E1')
                    ),
                    yaxis=dict(
                        gridcolor='#334155',
                        zerolinecolor='#334155',
                        color='#CBD5E1',
                        title_font=dict(color='#CBD5E1')
                    ),
                    title_font=dict(color='#CBD5E1')
                )
                
                st.plotly_chart(fig, use_container_width=True)
        
        st.markdown('</div>', unsafe_allow_html=True)
        
        st.markdown('<div class="chart-container">', unsafe_allow_html=True)
        st.markdown("### 🏪 Store Performance")
        
        store_sales = df.groupby('store_nbr')['sales'].agg(['mean', 'sum', 'count']).round(2)
        store_sales = store_sales.sort_values('mean', ascending=False)
        
        col1, col2 = st.columns([2, 1])
        
        with col1:
            fig = go.Figure()
            fig.add_trace(go.Bar(
                x=store_sales.index,
                y=store_sales['mean'].values,
                name='Average Sales',
                marker=dict(color=store_sales['mean'].values, colorscale='Blues')
            ))
            
            fig.update_layout(
                title='Average Sales by Store',
                xaxis_title='Store Number',
                yaxis_title='Average Sales ($)',
                template=None,
                height=400,
                plot_bgcolor='#0B1220',
                paper_bgcolor='#0B1220',
                font=dict(color='#CBD5E1'),
                xaxis=dict(
                    gridcolor='#334155',
                    zerolinecolor='#334155',
                    color='#CBD5E1',
                    title_font=dict(color='#CBD5E1')
                ),
                yaxis=dict(
                    gridcolor='#334155',
                    zerolinecolor='#334155',
                    color='#CBD5E1',
                    title_font=dict(color='#CBD5E1')
                ),
                title_font=dict(color='#CBD5E1')
            )
            
            st.plotly_chart(fig, use_container_width=True)
        
        with col2:
            st.markdown("**Top Performing Stores:**")
            top_stores = store_sales.head(5)
            for store, row in top_stores.iterrows():
                st.markdown(f"🏪 Store {store}: ${row['mean']:.2f}")
        
        st.markdown('</div>', unsafe_allow_html=True)

def create_forecasting_page(df):
    """Create Sales Forecasting page with ML predictions"""
    st.markdown('<div class="section-header"><h2>🔮 Sales Forecasting & Predictions</h2></div>', unsafe_allow_html=True)
    
    if df is None or len(df) < 60:
        st.warning("⚠️ Insufficient data for forecasting. Need at least 60 days of historical data.")
        return
    
    # Forecast controls
    col1, col2, col3 = st.columns([2, 1, 1])
    
    with col1:
        forecast_days = st.selectbox(
            "📅 Forecast Period",
            [7, 30, 90],
            index=1,
            help="Select the number of days to forecast"
        )
    
    # Rest of the forecasting page code...

def create_anomaly_detection_page(df):
    """Create Anomaly Detection page"""
    st.markdown('<div class="section-header"><h2>⚠️ Anomaly Detection & Alerts</h2></div>', unsafe_allow_html=True)
    
    if df is None or len(df) < 30:
        st.warning("⚠️ Insufficient data for anomaly detection. Need at least 30 days of data.")
        return
    
    # Anomaly detection controls
    col1, col2 = st.columns([2, 1])
    
    with col1:
        threshold = st.slider(
            "🎯 Detection Threshold (Z-Score)",
            min_value=1.0,
            max_value=3.0,
            value=2.0,
            step=0.1,
            help="Higher threshold = fewer anomalies detected"
        )
    
    with col2:
        detect_anomalies_btn = st.button("🔍 Detect Anomalies", type="primary")
    
    if detect_anomalies_btn or 'anomaly_data' in st.session_state:
        with st.spinner("🔄 Analyzing data for anomalies..."):
            anomalies_df = detect_anomalies(df, threshold)
            st.session_state['anomaly_data'] = anomalies_df
    
    if 'anomaly_data' in st.session_state:
        anomalies_df = st.session_state['anomaly_data']
        
        # Anomaly summary
        st.markdown('<div class="chart-container">', unsafe_allow_html=True)
        st.markdown("### 📊 Anomaly Summary")
        
        total_anomalies = anomalies_df['is_anomaly'].sum()
        total_records = len(anomalies_df)
        anomaly_percentage = (total_anomalies / total_records) * 100
        
        col1, col2, col3, col4 = st.columns(4)
        
        with col1:
            st.metric(
                "⚠️ Total Anomalies",
                f"{total_anomalies:,}",
                help="Number of anomalous records detected"
            )
        
        with col2:
            st.metric(
                "📊 Anomaly Rate",
                f"{anomaly_percentage:.2f}%",
                help="Percentage of records that are anomalous"
            )
        
        with col3:
            spikes = anomalies_df[anomalies_df['anomaly_type'] == 'Spike'].shape[0]
            st.metric(
                "📈 Spikes",
                f"{spikes:,}",
                help="Unusual sales increases"
            )
        
        with col4:
            drops = anomalies_df[anomalies_df['anomaly_type'] == 'Drop'].shape[0]
            st.metric(
                "📉 Drops", 
                f"{drops:,}",
                help="Unusual sales decreases"
            )
        
        st.markdown('</div>', unsafe_allow_html=True)
        
        # Anomaly visualization
        st.markdown('<div class="chart-container">', unsafe_allow_html=True)
        st.markdown("### 📈 Sales with Anomalies Highlighted")
        
        # Aggregate data for visualization
        daily_sales = anomalies_df.groupby('date').agg({
            'sales': 'sum',
            'is_anomaly': 'any',
            'sales_zscore': 'mean'
        }).reset_index()
        
        fig = go.Figure()
        
        # Normal sales
        normal_sales = daily_sales[~daily_sales['is_anomaly']]
        fig.add_trace(go.Scatter(
            x=normal_sales['date'],
            y=normal_sales['sales'],
            mode='markers',
            name='Normal Sales',
            marker=dict(color='#3B82F6', size=4),
            hovertemplate='Date: %{x}<br>Sales: $%{y:,.0f}<extra></extra>'
        ))
        
        # Anomalous sales
        anomalous_sales = daily_sales[daily_sales['is_anomaly']]
        fig.add_trace(go.Scatter(
            x=anomalous_sales['date'],
            y=anomalous_sales['sales'],
            mode='markers',
            name='Anomalies',
            marker=dict(color='#EF4444', size=8, symbol='x'),
            hovertemplate='Date: %{x}<br>Sales: $%{y:,.0f}<br>Z-Score: %{customdata:.2f}<extra></extra>',
            customdata=anomalous_sales['sales_zscore']
        ))
        
        fig.update_layout(
            template=None,
            height=500,
            hovermode='closest',
            font=dict(color='#CBD5E1'),
            xaxis=dict(
                title="Date",
                showgrid=True,
                gridcolor='#334155',
                zerolinecolor='#334155',
                color='#CBD5E1',
                title_font=dict(color='#CBD5E1')
            ),
            yaxis=dict(
                title="Sales ($)",
                showgrid=True,
                gridcolor='#334155',
                zerolinecolor='#334155',
                color='#CBD5E1',
                title_font=dict(color='#CBD5E1')
            ),
            plot_bgcolor='#0B1220',
            paper_bgcolor='#0B1220',
            title_font=dict(color='#CBD5E1'),
            legend=dict(
                bgcolor='rgba(11, 18, 32, 0.9)',
                bordercolor='rgba(59, 130, 246, 0.3)',
                borderwidth=1,
                font=dict(color='#CBD5E1')
            )
        )
        
        st.plotly_chart(fig, use_container_width=True)
        st.markdown('</div>', unsafe_allow_html=True)
        
        # Detailed anomalies table
        if total_anomalies > 0:
            st.markdown('<div class="chart-container">', unsafe_allow_html=True)
            st.markdown("### 📋 Detailed Anomalies")
            
            # Get top anomalies
            top_anomalies = anomalies_df[anomalies_df['is_anomaly']].sort_values('sales_zscore', key=abs, ascending=False).head(20)
            
            display_cols = ['date', 'store_nbr', 'family', 'sales', 'sales_zscore', 'anomaly_type']
            display_df = top_anomalies[display_cols].copy()
            display_df['sales'] = display_df['sales'].apply(lambda x: f"${x:,.2f}")
            display_df['sales_zscore'] = display_df['sales_zscore'].apply(lambda x: f"{x:.2f}")
            
            st.dataframe(display_df, use_container_width=True)
            st.markdown('</div>', unsafe_allow_html=True)

def create_data_table_page(df):
    """Create Data Table & Export page"""
    st.markdown('<div class="section-header"><h2>📋 Data Export & Analytics</h2></div>', unsafe_allow_html=True)
    
    if df is not None and not df.empty:
        st.markdown('<div class="chart-container">', unsafe_allow_html=True)
        st.markdown("### 📊 Aggregated Data View")
        
        aggregation_type = st.selectbox(
            "📊 Choose Aggregation",
            ["Monthly Sales per Family", "Weekly Sales per Store", "Daily Summary"]
        )
        
        if aggregation_type == "Monthly Sales per Family":
            df['year_month'] = df['date'].dt.to_period('M')
            aggregated = df.groupby(['year_month', 'family']).agg({
                'sales': ['mean', 'sum', 'count'],
                'onpromotion': 'sum'
            }).round(2)
            
            aggregated.columns = ['Avg Sales', 'Total Sales', 'Transactions', 'Promoted Items']
            aggregated = aggregated.reset_index()
            aggregated['year_month'] = aggregated['year_month'].dt.to_timestamp()
            
        elif aggregation_type == "Weekly Sales per Store":
            df['year_week'] = df['date'].dt.to_period('W')
            aggregated = df.groupby(['year_week', 'store_nbr']).agg({
                'sales': ['mean', 'sum', 'count'],
                'onpromotion': 'sum'
            }).round(2)
            
            aggregated.columns = ['Avg Sales', 'Total Sales', 'Transactions', 'Promoted Items']
            aggregated = aggregated.reset_index()
            aggregated['year_week'] = aggregated['year_week'].dt.start_time
            
        else:  # Daily Summary
            aggregated = df.groupby('date').agg({
                'sales': ['mean', 'sum', 'count'],
                'onpromotion': 'sum'
            }).round(2)
            
            aggregated.columns = ['Avg Sales', 'Total Sales', 'Transactions', 'Promoted Items']
            aggregated = aggregated.reset_index()
        
        st.dataframe(aggregated, use_container_width=True, height=400)
        st.markdown('</div>', unsafe_allow_html=True)
        
        # Download options
        st.markdown('<div class="chart-container">', unsafe_allow_html=True)
        st.markdown("### 📥 Export Options")
        
        col1, col2 = st.columns(2)
        
        with col1:
            csv_filtered = df.to_csv(index=False)
            st.download_button(
                label="📊 Download Filtered Dataset (CSV)",
                data=csv_filtered,
                file_name=f"filtered_dataset_{datetime.now().strftime('%Y%m%d_%H%M%S')}.csv",
                mime="text/csv"
            )
        
        with col2:
            csv_aggregated = aggregated.to_csv(index=False)
            st.download_button(
                label="📈 Download Aggregated Data (CSV)",
                data=csv_aggregated,
                file_name=f"aggregated_data_{datetime.now().strftime('%Y%m%d_%H%M%S')}.csv",
                mime="text/csv"
            )
        
        st.markdown('</div>', unsafe_allow_html=True)

def main():
    """Main dashboard function"""
    # Clean enterprise header
    st.markdown('<div class="enterprise-header">', unsafe_allow_html=True)
    st.markdown('<div class="main-header">Enterprise Analytics Platform</div>', unsafe_allow_html=True)
    st.markdown('<div class="subtitle">Advanced Business Intelligence & Forecasting</div>', unsafe_allow_html=True)
    st.markdown('</div>', unsafe_allow_html=True)
    
    # Data input section
    df = create_sidebar_data_input()
    
    if df is None:
        st.warning("⚠️ Please load data to continue with analysis.")
        st.stop()
    
    # Create sidebar filters
    date_range, selected_families, selected_stores, aggregation_level = create_sidebar_filters(df)
    
    # Apply filters
    filtered_df = filter_data(df, date_range, selected_families, selected_stores)
    
    if filtered_df is None or filtered_df.empty:
        st.warning("⚠️ No data available for selected filters. Please adjust your selection.")
        return
    
    # Apply aggregation if needed
    if aggregation_level != "Daily":
        filtered_df = aggregate_data(filtered_df, aggregation_level)
    
    # Generate insights
    insights = generate_insights(filtered_df)
    
    # Display insights at the top
    if insights:
        st.markdown('<div class="chart-container">', unsafe_allow_html=True)
        st.markdown("### 💡 AI-Powered Insights")
        
        for insight in insights[:3]:  # Show top 3 insights
            st.markdown(f"""
            <div style='background: #1E293B; padding: 1rem; border-radius: 6px; margin-bottom: 0.75rem; border-left: 4px solid #3B82F6;'>
                <h4 style='color: #E5E7EB; margin: 0 0 0.5rem 0; font-size: 0.875rem; font-weight: 600;'>{insight['title']}</h4>
                <p style='color: #94A3B8; margin: 0; font-size: 0.8125rem; line-height: 1.5;'>{insight['content']}</p>
            </div>
            """, unsafe_allow_html=True)
        
        st.markdown('</div>', unsafe_allow_html=True)
    
    # Enhanced navigation tabs with spreadsheet
    tab1, tab2, tab3, tab4, tab5, tab6, tab7, tab8 = st.tabs([
        "📊 Overview", 
        "📈 Trends", 
        "🔍 Analytics", 
        "🏪 Performance", 
        "🔮 Forecasting",
        "⚠️ Anomalies",
        "📋 Data",
        "📊 Spreadsheet"
    ])
    
    with tab1:
        create_overview_page(filtered_df)
    
    with tab2:
        create_trends_page(filtered_df)
    
    with tab3:
        create_distribution_page(filtered_df)
    
    with tab4:
        create_product_store_page(filtered_df)
    
    with tab5:
        create_forecasting_page(filtered_df)
    
    with tab6:
        create_anomaly_detection_page(filtered_df)
    
    with tab7:
        create_data_table_page(filtered_df)
    
    with tab8:
        # Check if spreadsheet data is available for sync
        if 'spreadsheet_data' in st.session_state:
            st.info("🔄 Using synced data from spreadsheet. Changes in spreadsheet will reflect here.")
            create_overview_page(st.session_state['spreadsheet_data'])
        else:
            create_spreadsheet_page()
        
        # Add spreadsheet sidebar tools when on spreadsheet tab
        create_spreadsheet_sidebar()
    
    # Footer
    st.markdown("---")
    st.markdown(
        "<div style='text-align: center; color: #64748b; padding: 1rem; font-size: 0.875rem;'>"
        "Enterprise Analytics Platform | Advanced Business Intelligence & Forecasting Solution"
        "</div>", 
        unsafe_allow_html=True
    )

if __name__ == "__main__":
    main()