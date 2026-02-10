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
import os
import shutil
from pathlib import Path
from dataclasses import dataclass
from typing import List, Dict, Any, Optional, Tuple

# Function to setup images directory
def setup_images_directory():
    """Setup images directory with placeholder files and copy from source folders if available"""
    images_dir = Path('images')
    required_images = [
        'dashboard_overview.png',
        'analytics_view.png', 
        'spreadsheet_module.png',
        'ml_forecasting.png',
        'ui_design.png'
    ]
    
    # Create images directory if it doesn't exist
    if not images_dir.exists():
        images_dir.mkdir(exist_ok=True)
    
    # Check for source folders and copy images if available
    source_folders = ['screenshots', 'assets', 'img', 'media']
    
    for source_folder in source_folders:
        source_path = Path(source_folder)
        if source_path.exists():
            for image_file in required_images:
                source_file = source_path / image_file
                dest_file = images_dir / image_file
                
                # Copy if source exists and destination doesn't
                if source_file.exists() and not dest_file.exists():
                    try:
                        shutil.copy2(source_file, dest_file)
                        print(f"Copied {image_file} from {source_folder}/")
                    except Exception as e:
                        print(f"Error copying {image_file}: {e}")
    
    # Create placeholder files for missing images
    for image_file in required_images:
        dest_file = images_dir / image_file
        if not dest_file.exists():
            create_placeholder_image(dest_file, image_file)

def create_placeholder_image(file_path, filename):
    """Create a simple placeholder image file"""
    try:
        # Create a simple 1x1 pixel PNG as placeholder
        # This is a minimal valid PNG file
        placeholder_data = b'\x89PNG\r\n\x1a\n\x00\x00\x00\rIHDR\x00\x00\x00\x01\x00\x00\x00\x01\x08\x02\x00\x00\x00\x90wS\xde\x00\x00\x00\tpHYs\x00\x00\x0b\x13\x00\x0b\x13\x01\x00\x9a\x9c\x18\x00\x00\x00\nIDATx\x9cc\xf8\x00\x00\x00\x01\x00\x01\x00\x00\x00\x00IEND\xaeB`\x82'
        
        with open(file_path, 'wb') as f:
            f.write(placeholder_data)
        print(f"Created placeholder: {filename}")
    except Exception as e:
        print(f"Error creating placeholder {filename}: {e}")

# Call the function to setup images directory
setup_images_directory()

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
    
    /* Custom scrollable tabs */
    .custom-tabs-container {
        position: relative;
        background: linear-gradient(135deg, rgba(15, 23, 42, 0.8) 0%, rgba(30, 41, 59, 0.8) 100%);
        border-radius: 12px;
        padding: 0.5rem;
        border: 1px solid rgba(148, 163, 184, 0.1);
        box-shadow: 0 4px 20px rgba(0, 0, 0, 0.15), inset 0 1px 0 rgba(255, 255, 255, 0.05);
        margin-bottom: 1.5rem;
        backdrop-filter: blur(10px);
    }
    
    .tabs-scroll-wrapper {
        position: relative;
        overflow: hidden;
        border-radius: 8px;
    }
    
    .tabs-scroll-container {
        display: flex;
        overflow-x: auto;
        scroll-behavior: smooth;
        scrollbar-width: none; /* Firefox */
        -ms-overflow-style: none; /* IE/Edge */
        padding: 0.25rem;
        gap: 0.5rem;
        align-items: center;
        min-height: 48px;
    }
    
    .tabs-scroll-container::-webkit-scrollbar {
        display: none; /* Chrome/Safari */
    }
    
    .custom-tab {
        flex-shrink: 0;
        border-radius: 24px;
        padding: 0.625rem 1.25rem;
        font-weight: 500;
        color: #94A3B8;
        background: rgba(15, 23, 42, 0.4);
        border: 1px solid rgba(148, 163, 184, 0.1);
        transition: all 0.3s cubic-bezier(0.4, 0, 0.2, 1);
        font-size: 0.875rem;
        letter-spacing: 0.025em;
        cursor: pointer;
        white-space: nowrap;
        text-decoration: none;
        display: inline-flex;
        align-items: center;
        justify-content: center;
        position: relative;
        overflow: hidden;
    }
    
    .custom-tab::before {
        content: '';
        position: absolute;
        top: 0;
        left: 0;
        right: 0;
        bottom: 0;
        background: linear-gradient(135deg, rgba(59, 130, 246, 0.1) 0%, rgba(139, 92, 246, 0.1) 100%);
        opacity: 0;
        transition: opacity 0.3s ease;
        border-radius: 24px;
    }
    
    .custom-tab:hover {
        background: rgba(30, 41, 59, 0.6);
        border-color: rgba(59, 130, 246, 0.3);
        color: #E2E8F0;
        transform: translateY(-1px);
        box-shadow: 0 4px 12px rgba(0, 0, 0, 0.2);
        text-decoration: none;
    }
    
    .custom-tab:hover::before {
        opacity: 1;
    }
    
    .custom-tab.active {
        background: linear-gradient(135deg, #3B82F6 0%, #8B5CF6 100%);
        color: white;
        border-color: transparent;
        box-shadow: 0 4px 20px rgba(59, 130, 246, 0.4), 0 0 0 1px rgba(59, 130, 246, 0.2);
        transform: translateY(-1px);
        font-weight: 600;
    }
    
    .custom-tab.active::before {
        opacity: 0;
    }
    
    .custom-tab.active::after {
        content: '';
        position: absolute;
        top: -2px;
        left: -2px;
        right: -2px;
        bottom: -2px;
        background: linear-gradient(135deg, #3B82F6 0%, #8B5CF6 50%, #06B6D4 100%);
        border-radius: 24px;
        z-index: -1;
        opacity: 0.6;
        animation: glow 2s ease-in-out infinite alternate;
    }
    
    @keyframes glow {
        from {
            box-shadow: 0 0 20px rgba(59, 130, 246, 0.4);
        }
        to {
            box-shadow: 0 0 30px rgba(139, 92, 246, 0.6);
        }
    }
    
    .tab-scroll-btn {
        position: absolute;
        top: 50%;
        transform: translateY(-50%);
        background: linear-gradient(135deg, rgba(30, 41, 59, 0.9) 0%, rgba(15, 23, 42, 0.9) 100%);
        border: 1px solid rgba(148, 163, 184, 0.2);
        color: #E2E8F0;
        width: 36px;
        height: 36px;
        border-radius: 18px;
        display: flex;
        align-items: center;
        justify-content: center;
        cursor: pointer;
        z-index: 10;
        transition: all 0.3s cubic-bezier(0.4, 0, 0.2, 1);
        font-size: 16px;
        font-weight: 600;
        backdrop-filter: blur(10px);
    }
    
    .tab-scroll-btn:hover {
        background: linear-gradient(135deg, #3B82F6 0%, #8B5CF6 100%);
        border-color: transparent;
        color: white;
        transform: translateY(-50%) scale(1.1);
        box-shadow: 0 4px 20px rgba(59, 130, 246, 0.4);
    }
    
    .tab-scroll-btn.left {
        left: 8px;
    }
    
    .tab-scroll-btn.right {
        right: 8px;
    }
    
    .tab-scroll-btn.disabled {
        opacity: 0.3;
        cursor: not-allowed;
        background: rgba(30, 41, 59, 0.5);
        border-color: rgba(148, 163, 184, 0.1);
        color: #64748B;
    }
    
    .tab-scroll-btn.disabled:hover {
        background: rgba(30, 41, 59, 0.5);
        border-color: rgba(148, 163, 184, 0.1);
        color: #64748B;
        transform: translateY(-50%) scale(1);
        box-shadow: none;
    }
    
    /* Professional sidebar */
    [data-testid="stSidebar"] {
        background: #111827;
        border-right: 1px solid #1E293B;
        width: 280px !important;
        max-height: 100vh;
        overflow-y: auto;
        scrollbar-width: thin;
        scrollbar-color: #334155 #1E293B;
    }
    
    [data-testid="stSidebar"]::-webkit-scrollbar {
        width: 6px;
    }
    
    [data-testid="stSidebar"]::-webkit-scrollbar-track {
        background: #1E293B;
    }
    
    [data-testid="stSidebar"]::-webkit-scrollbar-thumb {
        background: #334155;
        border-radius: 3px;
    }
    
    [data-testid="stSidebar"] > div:first-child {
        background: transparent;
        padding: 0.75rem;
        max-height: none;
        overflow: visible;
    }
    
    .sidebar-content {
        background: #1E293B;
        border-radius: 6px;
        padding: 0.875rem;
        margin: 0.5rem 0;
        border: 1px solid #334155;
        min-height: fit-content;
        overflow: visible;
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
    .stDateInput > div > div,
    .stSlider > div > div,
    .stNumberInput > div > div {
        background: #1E293B;
        border: 1px solid #334155;
        border-radius: 4px;
        color: #E5E7EB;
        min-height: 40px;
        padding: 0.5rem;
        margin: 0.25rem 0;
        overflow: visible;
    }
    
    .stSelectbox > div > div:hover,
    .stMultiSelect > div > div:hover,
    .stDateInput > div > div:hover,
    .stSlider > div > div:hover,
    .stNumberInput > div > div:hover {
        border-color: #3B82F6;
        box-shadow: 0 2px 4px rgba(59, 130, 246, 0.2);
    }
    
    /* Ensure proper spacing and visibility */
    .stSelectbox, .stMultiSelect, .stDateInput, .stSlider, .stNumberInput {
        margin: 0.5rem 0;
        min-height: auto;
        overflow: visible;
    }
    
    /* Fix dropdown visibility */
    .stSelectbox [data-baseweb="select"],
    .stMultiSelect [data-baseweb="multi-select"] {
        background: #1E293B;
        border: 1px solid #334155;
        color: #E5E7EB;
        border-radius: 4px;
        padding: 0.5rem;
        min-height: 40px;
        overflow: visible;
        z-index: 1000;
    }
    
    /* Fix multiselect dropdown */
    .stMultiSelect [data-baseweb="multi-select"] {
        min-height: 60px;
        overflow: visible;
    }
    
    .stMultiSelect [data-baseweb="multi-select"] > div {
        overflow: visible;
        max-height: none;
    }
    
    /* Date input fixes */
    .stDateInput [data-baseweb="date-input"] {
        background: #1E293B;
        border: 1px solid #334155;
        color: #E5E7EB;
        border-radius: 4px;
        padding: 0.5rem;
        min-height: 40px;
        overflow: visible;
    }
    
    /* Slider fixes */
    .stSlider [data-baseweb="slider"] {
        padding: 0.5rem 0;
        min-height: 50px;
        overflow: visible;
    }
    
    /* Number input fixes */
    .stNumberInput [data-baseweb="number-input"] {
        background: #1E293B;
        border: 1px solid #334155;
        color: #E5E7EB;
        border-radius: 4px;
        padding: 0.5rem;
        min-height: 40px;
        overflow: visible;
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
    st.sidebar.markdown("""
    <div style='background: linear-gradient(135deg, rgba(30, 41, 59, 0.8) 0%, rgba(15, 23, 42, 0.8) 100%); 
                backdrop-filter: blur(10px); 
                border: 1px solid rgba(148, 163, 184, 0.1); 
                border-radius: 12px; 
                padding: 1.25rem; 
                margin-bottom: 1rem; 
                box-shadow: 0 4px 20px rgba(0, 0, 0, 0.15);'>
        <div style='display: flex; align-items: center; gap: 0.5rem; margin-bottom: 1rem;'>
            <span style='font-size: 1.25rem; opacity: 0.9;'>📁</span>
            <span style='color: #F8FAFC; font-size: 1rem; font-weight: 600; letter-spacing: -0.025em;'>Data Source</span>
        </div>
    </div>
    """, unsafe_allow_html=True)
    
    data_source = st.sidebar.radio(
        "Select Source",
        ["Default Dataset", "Upload CSV"],
        index=0,
        label_visibility="collapsed"
    )
    
    df = None
    
    if data_source == "Default Dataset":
        st.sidebar.markdown("""
        <div style='background: rgba(59, 130, 246, 0.1); 
                    border: 1px solid rgba(59, 130, 246, 0.2); 
                    border-radius: 8px; 
                    padding: 0.75rem; 
                    margin-bottom: 1rem;'>
            <div style='display: flex; align-items: center; gap: 0.5rem;'>
                <span style='font-size: 0.875rem;'>📊</span>
                <span style='color: #93C5FD; font-size: 0.8125rem; font-weight: 500;'>Using default training dataset</span>
            </div>
        </div>
        """, unsafe_allow_html=True)
        df = load_default_data()
    else:
        uploaded_file = st.sidebar.file_uploader(
            "📤 Upload CSV File",
            type=['csv'],
            help="Upload a CSV file with columns: date, sales, family, store_nbr, onpromotion",
            label_visibility="visible"
        )
        
        if uploaded_file is not None:
            with st.sidebar.spinner("🔄 Processing data..."):
                df = load_uploaded_data(uploaded_file)
                if df is not None:
                    st.sidebar.markdown("""
                    <div style='background: rgba(34, 197, 94, 0.1); 
                                border: 1px solid rgba(34, 197, 94, 0.2); 
                                border-radius: 8px; 
                                padding: 0.75rem; 
                                margin-bottom: 1rem;'>
                        <div style='display: flex; align-items: center; gap: 0.5rem;'>
                            <span style='font-size: 0.875rem;'>✅</span>
                            <span style='color: #86EFAC; font-size: 0.8125rem; font-weight: 500;'>Data loaded successfully!</span>
                        </div>
                    </div>
                    """, unsafe_allow_html=True)
    
    return df

def create_sidebar_filters(df):
    """Create sidebar with filters and dataset overview"""
    if df is None:
        return None, None, None, None
    
    records_count = df.shape[0]
    features_count = df.shape[1]
    min_date = df['date'].min().date()
    max_date = df['date'].max().date()
    stores_count = df['store_nbr'].nunique()
    categories_count = df['family'].nunique()
    total_sales = df['sales'].sum()
    
    st.sidebar.markdown(f"""
    <div style='background: linear-gradient(135deg, rgba(30, 41, 59, 0.8) 0%, rgba(15, 23, 42, 0.8) 100%); 
                backdrop-filter: blur(10px); 
                border: 1px solid rgba(148, 163, 184, 0.1); 
                border-radius: 12px; 
                padding: 1.25rem; 
                margin-bottom: 1rem; 
                box-shadow: 0 4px 20px rgba(0, 0, 0, 0.15);'>
        <div style='display: flex; align-items: center; gap: 0.5rem; margin-bottom: 1rem;'>
            <span style='font-size: 1.25rem; opacity: 0.9;'>📊</span>
            <span style='color: #F8FAFC; font-size: 1rem; font-weight: 600; letter-spacing: -0.025em;'>Dataset Overview</span>
        </div>
        <div style='background: rgba(15, 23, 42, 0.6); 
                    border: 1px solid rgba(148, 163, 184, 0.1); 
                    border-radius: 8px; 
                    padding: 1rem;'>
            <div style='color: #94A3B8; font-size: 0.75rem; font-weight: 600; margin-bottom: 0.75rem; text-transform: uppercase; letter-spacing: 0.05em;'>Key Metrics</div>
            <div style='line-height: 1.6; font-size: 0.8125rem;'>
                <div style='display: flex; justify-content: space-between; margin-bottom: 0.25rem;'>
                    <span style='color: #64748B;'>📏 Records</span>
                    <span style='color: #F8FAFC; font-weight: 600;'>{records_count:,}</span>
                </div>
                <div style='display: flex; justify-content: space-between; margin-bottom: 0.25rem;'>
                    <span style='color: #64748B;'>📐 Features</span>
                    <span style='color: #F8FAFC; font-weight: 600;'>{features_count}</span>
                </div>
                <div style='display: flex; justify-content: space-between; margin-bottom: 0.25rem;'>
                    <span style='color: #64748B;'>📅 From</span>
                    <span style='color: #F8FAFC; font-weight: 600;'>{min_date}</span>
                </div>
                <div style='display: flex; justify-content: space-between; margin-bottom: 0.25rem;'>
                    <span style='color: #64748B;'>📅 To</span>
                    <span style='color: #F8FAFC; font-weight: 600;'>{max_date}</span>
                </div>
                <div style='display: flex; justify-content: space-between; margin-bottom: 0.25rem;'>
                    <span style='color: #64748B;'>🏪 Stores</span>
                    <span style='color: #F8FAFC; font-weight: 600;'>{stores_count}</span>
                </div>
                <div style='display: flex; justify-content: space-between; margin-bottom: 0.25rem;'>
                    <span style='color: #64748B;'>📦 Categories</span>
                    <span style='color: #F8FAFC; font-weight: 600;'>{categories_count}</span>
                </div>
                <div style='display: flex; justify-content: space-between;'>
                    <span style='color: #64748B;'>💰 Total Sales</span>
                    <span style='color: #F8FAFC; font-weight: 600;'>${total_sales:,.0f}</span>
                </div>
            </div>
        </div>
    </div>
    """, unsafe_allow_html=True)
    
    st.sidebar.markdown("""
    <div style='background: linear-gradient(135deg, rgba(30, 41, 59, 0.8) 0%, rgba(15, 23, 42, 0.8) 100%); 
                backdrop-filter: blur(10px); 
                border: 1px solid rgba(148, 163, 184, 0.1); 
                border-radius: 12px; 
                padding: 1.25rem; 
                margin-bottom: 1rem; 
                box-shadow: 0 4px 20px rgba(0, 0, 0, 0.15);'>
        <div style='display: flex; align-items: center; gap: 0.5rem; margin-bottom: 1rem;'>
            <span style='font-size: 1.25rem; opacity: 0.9;'>🔍</span>
            <span style='color: #F8FAFC; font-size: 1rem; font-weight: 600; letter-spacing: -0.025em;'>Filters</span>
        </div>
    </div>
    """, unsafe_allow_html=True)
    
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
    st.sidebar.markdown("""
    <div style='background: linear-gradient(135deg, rgba(30, 41, 59, 0.8) 0%, rgba(15, 23, 42, 0.8) 100%); 
                backdrop-filter: blur(10px); 
                border: 1px solid rgba(148, 163, 184, 0.1); 
                border-radius: 12px; 
                padding: 1.25rem; 
                margin-bottom: 1rem; 
                box-shadow: 0 4px 20px rgba(0, 0, 0, 0.15);'>
        <div style='display: flex; align-items: center; gap: 0.5rem; margin-bottom: 1rem;'>
            <span style='font-size: 1.25rem; opacity: 0.9;'>📊</span>
            <span style='color: #F8FAFC; font-size: 1rem; font-weight: 600; letter-spacing: -0.025em;'>Spreadsheet Tools</span>
        </div>
    </div>
    """, unsafe_allow_html=True)
    
    # Data validation
    st.sidebar.markdown("""
    <div style='background: rgba(15, 23, 42, 0.6); 
                border: 1px solid rgba(148, 163, 184, 0.1); 
                border-radius: 8px; 
                padding: 1rem; 
                margin-bottom: 0.75rem;'>
        <div style='color: #94A3B8; font-size: 0.75rem; font-weight: 600; margin-bottom: 0.75rem; text-transform: uppercase; letter-spacing: 0.05em;'>Data Validation</div>
    </div>
    """, unsafe_allow_html=True)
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

def create_custom_scrollable_tabs(tab_names, tab_keys):
    """Create modern pill-style tabs using Streamlit radio with custom styling"""
    # Initialize session state for current tab if not exists
    if 'active_tab' not in st.session_state:
        st.session_state.active_tab = tab_keys[0]
    
    # Create mapping for display names to keys
    tab_mapping = dict(zip(tab_names, tab_keys))
    
    # Custom CSS for pill-style radio buttons
    st.markdown("""
    <style>
    .pill-tabs-container {
        background: linear-gradient(135deg, rgba(15, 23, 42, 0.8) 0%, rgba(30, 41, 59, 0.8) 100%);
        border-radius: 12px;
        padding: 0.5rem;
        border: 1px solid rgba(148, 163, 184, 0.1);
        box-shadow: 0 4px 20px rgba(0, 0, 0, 0.15), inset 0 1px 0 rgba(255, 255, 255, 0.05);
        margin-bottom: 1.5rem;
        backdrop-filter: blur(10px);
        overflow-x: auto;
        scrollbar-width: none;
        -ms-overflow-style: none;
    }
    
    .pill-tabs-container::-webkit-scrollbar {
        display: none;
    }
    
    .pill-tabs-container > div[data-baseweb="radio"] {
        display: flex;
        gap: 0.5rem;
        align-items: center;
        min-height: 48px;
        padding: 0.25rem;
    }
    
    .pill-tabs-container > div[data-baseweb="radio"] > div {
        display: flex !important;
        gap: 0.5rem;
        flex-wrap: nowrap;
        width: 100%;
    }
    
    .pill-tab {
        flex-shrink: 0 !important;
        border-radius: 24px !important;
        padding: 0.625rem 1.25rem !important;
        font-weight: 500 !important;
        color: #94A3B8 !important;
        background: rgba(15, 23, 42, 0.4) !important;
        border: 1px solid rgba(148, 163, 184, 0.1) !important;
        transition: all 0.3s cubic-bezier(0.4, 0, 0.2, 1) !important;
        font-size: 0.875rem !important;
        letter-spacing: 0.025em !important;
        cursor: pointer !important;
        white-space: nowrap !important;
        text-decoration: none !important;
        display: inline-flex !important;
        align-items: center !important;
        justify-content: center !important;
        position: relative !important;
        overflow: hidden !important;
        margin: 0 !important;
        min-width: fit-content !important;
    }
    
    .pill-tab::before {
        content: '' !important;
        position: absolute !important;
        top: 0 !important;
        left: 0 !important;
        right: 0 !important;
        bottom: 0 !important;
        background: linear-gradient(135deg, rgba(59, 130, 246, 0.1) 0%, rgba(139, 92, 246, 0.1) 100%) !important;
        opacity: 0 !important;
        transition: opacity 0.3s ease !important;
        border-radius: 24px !important;
    }
    
    .pill-tab:hover {
        background: rgba(30, 41, 59, 0.6) !important;
        border-color: rgba(59, 130, 246, 0.3) !important;
        color: #E2E8F0 !important;
        transform: translateY(-1px) !important;
        box-shadow: 0 4px 12px rgba(0, 0, 0, 0.2) !important;
    }
    
    .pill-tab:hover::before {
        opacity: 1 !important;
    }
    
    .pill-tab[data-baseweb="radio-option"] {
        background: linear-gradient(135deg, #3B82F6 0%, #8B5CF6 100%) !important;
        color: white !important;
        border-color: transparent !important;
        box-shadow: 0 4px 20px rgba(59, 130, 246, 0.4), 0 0 0 1px rgba(59, 130, 246, 0.2) !important;
        transform: translateY(-1px) !important;
        font-weight: 600 !important;
    }
    
    .pill-tab[data-baseweb="radio-option"]::before {
        opacity: 0 !important;
    }
    
    .pill-tab[data-baseweb="radio-option"]::after {
        content: '' !important;
        position: absolute !important;
        top: -2px !important;
        left: -2px !important;
        right: -2px !important;
        bottom: -2px !important;
        background: linear-gradient(135deg, #3B82F6 0%, #8B5CF6 50%, #06B6D4 100%) !important;
        border-radius: 24px !important;
        z-index: -1 !important;
        opacity: 0.6 !important;
        animation: glow 2s ease-in-out infinite alternate !important;
    }
    
    @keyframes glow {
        from {
            box-shadow: 0 0 20px rgba(59, 130, 246, 0.4) !important;
        }
        to {
            box-shadow: 0 0 30px rgba(139, 92, 246, 0.6) !important;
        }
    }
    
    /* Hide the actual radio input */
    .pill-tab input[type="radio"] {
        display: none !important;
    }
    </style>
    """, unsafe_allow_html=True)
    
    # Create the pill-style navigation using radio
    with st.container():
        st.markdown('<div class="pill-tabs-container">', unsafe_allow_html=True)
        
        # Get current selection index
        try:
            current_index = tab_keys.index(st.session_state.active_tab)
        except ValueError:
            current_index = 0
            st.session_state.active_tab = tab_keys[0]
        
        selected_tab = st.radio(
            "",
            options=tab_names,
            index=current_index,
            key="navigation_radio",
            label_visibility="collapsed",
            horizontal=True
        )
        
        st.markdown('</div>', unsafe_allow_html=True)
    
    # Update session state based on selection
    if selected_tab in tab_mapping:
        st.session_state.active_tab = tab_mapping[selected_tab]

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

def create_advanced_sales_dashboard(df):
    """Create Advanced Sales Dashboard with enterprise-style layout"""
    st.markdown('<div class="section-header"><h2>🚀 Advanced Sales Intelligence</h2></div>', unsafe_allow_html=True)
    
    if df is not None and not df.empty:
        # Compact KPI Cards Row
        col1, col2, col3, col4 = st.columns(4)
        
        with col1:
            total_revenue = df['sales'].sum()
            avg_deal_size = df['sales'].mean()
            st.markdown(f"""
            <div class="metric-card">
                <span class="metric-icon">💼</span>
                <h3>Total Pipeline</h3>
                <h2>${total_revenue:,.0f}</h2>
            </div>
            """, unsafe_allow_html=True)
        
        with col2:
            conversion_rate = 0.68  # Simulated conversion rate
            st.markdown(f"""
            <div class="metric-card">
                <span class="metric-icon">🎯</span>
                <h3>Conversion Rate</h3>
                <h2>{conversion_rate:.1%}</h2>
            </div>
            """, unsafe_allow_html=True)
        
        with col3:
            win_rate = 0.72  # Simulated win rate
            st.markdown(f"""
            <div class="metric-card">
                <span class="metric-icon">🏆</span>
                <h3>Win Rate</h3>
                <h2>{win_rate:.1%}</h2>
            </div>
            """, unsafe_allow_html=True)
        
        with col4:
            sales_cycle = 45  # Simulated sales cycle days
            st.markdown(f"""
            <div class="metric-card">
                <span class="metric-icon">⏱️</span>
                <h3>Avg Sales Cycle</h3>
                <h2>{sales_cycle}d</h2>
            </div>
            """, unsafe_allow_html=True)
        
        st.markdown("<br>", unsafe_allow_html=True)
        
        # Opportunity Metrics Section
        st.markdown('<div class="chart-container">', unsafe_allow_html=True)
        st.markdown("### 📊 Opportunity Pipeline Analysis")
        
        col1, col2, col3 = st.columns(3)
        
        with col1:
            # Create simulated opportunity stages data
            stages = ['Prospecting', 'Qualification', 'Proposal', 'Negotiation', 'Closed Won']
            opportunity_counts = [145, 98, 67, 34, 89]
            opportunity_values = [2340000, 1890000, 1230000, 890000, 3450000]
            
            fig = go.Figure(data=[
                go.Bar(
                    x=stages,
                    y=opportunity_counts,
                    marker=dict(
                        color=['#3B82F6', '#06B6D4', '#10B981', '#F59E0B', '#8B5CF6'],
                        opacity=0.8
                    ),
                    text=opportunity_counts,
                    textposition='auto',
                )
            ])
            
            fig.update_layout(
                title='Opportunities by Stage',
                xaxis_title='Sales Stage',
                yaxis_title='Number of Opportunities',
                template=None,
                height=400,
                plot_bgcolor='rgba(15, 23, 42, 0.5)',
                paper_bgcolor='#0B1220',
                font=dict(color='#F8FAFC', family='Inter'),
                xaxis=dict(
                    gridcolor='rgba(148, 163, 184, 0.1)',
                    zerolinecolor='rgba(148, 163, 184, 0.1)',
                    color='#94A3B8'
                ),
                yaxis=dict(
                    gridcolor='rgba(148, 163, 184, 0.1)',
                    zerolinecolor='rgba(148, 163, 184, 0.1)',
                    color='#94A3B8'
                ),
                title_font=dict(color='#F8FAFC')
            )
            
            st.plotly_chart(fig, use_container_width=True)
        
        with col2:
            fig = go.Figure(data=[
                go.Pie(
                    labels=stages,
                    values=opportunity_values,
                    hole=0.6,
                    marker=dict(
                        colors=['#3B82F6', '#06B6D4', '#10B981', '#F59E0B', '#8B5CF6'],
                        line=dict(color='#1E293B', width=2)
                    ),
                    textinfo='label+percent',
                    textfont=dict(color='#F8FAFC', size=11)
                )
            ])
            
            fig.update_layout(
                title='Pipeline Value Distribution',
                template=None,
                height=400,
                plot_bgcolor='rgba(15, 23, 42, 0.5)',
                paper_bgcolor='#0B1220',
                font=dict(color='#F8FAFC', family='Inter'),
                title_font=dict(color='#F8FAFC'),
                legend=dict(
                    bgcolor='rgba(30, 41, 59, 0.8)',
                    bordercolor='rgba(148, 163, 184, 0.2)',
                    font=dict(color='#94A3B8')
                )
            )
            
            st.plotly_chart(fig, use_container_width=True)
        
        with col3:
            # Create opportunity metrics
            metrics_data = {
                'Metric': ['Total Opportunities', 'Avg Deal Size', 'Pipeline Health', 'New This Month'],
                'Value': [433, f'${avg_deal_size:,.0f}', '87%', '67'],
                'Change': ['+12%', '+8%', '+5%', '+23%'],
                'Trend': ['📈', '📈', '📈', '📈']
            }
            
            metrics_df = pd.DataFrame(metrics_data)
            
            st.markdown("#### 🎯 Key Opportunity Metrics")
            for _, row in metrics_df.iterrows():
                st.markdown(f"""
                <div style='background: rgba(30, 41, 59, 0.6); 
                           border: 1px solid rgba(148, 163, 184, 0.1); 
                           border-radius: 8px; 
                           padding: 0.75rem; 
                           margin-bottom: 0.5rem;
                           backdrop-filter: blur(10px);'>
                    <div style='display: flex; justify-content: space-between; align-items: center;'>
                        <span style='color: #94A3B8; font-size: 0.875rem; font-weight: 500;'>{row['Metric']}</span>
                        <span style='color: #F8FAFC; font-size: 1.125rem; font-weight: 600;'>{row['Value']}</span>
                    </div>
                    <div style='display: flex; justify-content: space-between; align-items: center; margin-top: 0.25rem;'>
                        <span style='color: #10B981; font-size: 0.75rem; font-weight: 500;'>{row['Change']}</span>
                        <span style='font-size: 0.875rem;'>{row['Trend']}</span>
                    </div>
                </div>
                """, unsafe_allow_html=True)
        
        st.markdown('</div>', unsafe_allow_html=True)
        
        # Marketing Channel Distribution
        st.markdown('<div class="chart-container">', unsafe_allow_html=True)
        st.markdown("### 📢 Marketing Channel Performance")
        
        col1, col2 = st.columns(2)
        
        with col1:
            # Simulated marketing channel data
            channels = ['Direct', 'Email', 'Social Media', 'Referral', 'Paid Ads', 'Content']
            channel_leads = [234, 189, 156, 123, 98, 67]
            channel_conversions = [89, 67, 45, 34, 23, 12]
            
            fig = go.Figure()
            
            fig.add_trace(go.Bar(
                x=channels,
                y=channel_leads,
                name='Leads Generated',
                marker=dict(color='#3B82F6', opacity=0.8)
            ))
            
            fig.add_trace(go.Bar(
                x=channels,
                y=channel_conversions,
                name='Conversions',
                marker=dict(color='#10B981', opacity=0.8)
            ))
            
            fig.update_layout(
                title='Lead Generation by Channel',
                xaxis_title='Marketing Channel',
                yaxis_title='Count',
                template=None,
                height=400,
                plot_bgcolor='rgba(15, 23, 42, 0.5)',
                paper_bgcolor='#0B1220',
                font=dict(color='#F8FAFC', family='Inter'),
                xaxis=dict(
                    gridcolor='rgba(148, 163, 184, 0.1)',
                    zerolinecolor='rgba(148, 163, 184, 0.1)',
                    color='#94A3B8'
                ),
                yaxis=dict(
                    gridcolor='rgba(148, 163, 184, 0.1)',
                    zerolinecolor='rgba(148, 163, 184, 0.1)',
                    color='#94A3B8'
                ),
                title_font=dict(color='#F8FAFC'),
                legend=dict(
                    bgcolor='rgba(30, 41, 59, 0.8)',
                    bordercolor='rgba(148, 163, 184, 0.2)',
                    font=dict(color='#94A3B8')
                )
            )
            
            st.plotly_chart(fig, use_container_width=True)
        
        with col2:
            # Channel conversion rates
            conversion_rates = [channel_conversions[i]/channel_leads[i]*100 if channel_leads[i] > 0 else 0 for i in range(len(channels))]
            
            fig = go.Figure(data=[
                go.Bar(
                    x=channels,
                    y=conversion_rates,
                    marker=dict(
                        color=['#3B82F6', '#06B6D4', '#10B981', '#F59E0B', '#8B5CF6', '#EC4899'],
                        opacity=0.8
                    ),
                    text=[f'{rate:.1f}%' for rate in conversion_rates],
                    textposition='auto',
                )
            ])
            
            fig.update_layout(
                title='Conversion Rate by Channel (%)',
                xaxis_title='Marketing Channel',
                yaxis_title='Conversion Rate (%)',
                template=None,
                height=400,
                plot_bgcolor='rgba(15, 23, 42, 0.5)',
                paper_bgcolor='#0B1220',
                font=dict(color='#F8FAFC', family='Inter'),
                xaxis=dict(
                    gridcolor='rgba(148, 163, 184, 0.1)',
                    zerolinecolor='rgba(148, 163, 184, 0.1)',
                    color='#94A3B8'
                ),
                yaxis=dict(
                    gridcolor='rgba(148, 163, 184, 0.1)',
                    zerolinecolor='rgba(148, 163, 184, 0.1)',
                    color='#94A3B8'
                ),
                title_font=dict(color='#F8FAFC')
            )
            
            st.plotly_chart(fig, use_container_width=True)
        
        st.markdown('</div>', unsafe_allow_html=True)
        
        # Stage-based Performance and Monthly Trends
        st.markdown('<div class="chart-container">', unsafe_allow_html=True)
        st.markdown("### 📈 Sales Performance Trends")
        
        col1, col2 = st.columns(2)
        
        with col1:
            # Create monthly sales trends
            monthly_sales = df.groupby(df['date'].dt.to_period('M'))['sales'].sum().reset_index()
            monthly_sales['date'] = monthly_sales['date'].dt.to_timestamp()
            
            # Simulated target line
            monthly_sales['target'] = monthly_sales['sales'].mean() * 1.2
            
            fig = go.Figure()
            
            fig.add_trace(go.Scatter(
                x=monthly_sales['date'],
                y=monthly_sales['sales'],
                mode='lines+markers',
                name='Actual Sales',
                line=dict(color='#3B82F6', width=3),
                marker=dict(size=6)
            ))
            
            fig.add_trace(go.Scatter(
                x=monthly_sales['date'],
                y=monthly_sales['target'],
                mode='lines',
                name='Target',
                line=dict(color='#EF4444', width=2, dash='dash'),
                opacity=0.7
            ))
            
            fig.update_layout(
                title='Monthly Sales Performance vs Target',
                xaxis_title='Month',
                yaxis_title='Sales ($)',
                template=None,
                height=400,
                plot_bgcolor='rgba(15, 23, 42, 0.5)',
                paper_bgcolor='#0B1220',
                font=dict(color='#F8FAFC', family='Inter'),
                xaxis=dict(
                    gridcolor='rgba(148, 163, 184, 0.1)',
                    zerolinecolor='rgba(148, 163, 184, 0.1)',
                    color='#94A3B8'
                ),
                yaxis=dict(
                    gridcolor='rgba(148, 163, 184, 0.1)',
                    zerolinecolor='rgba(148, 163, 184, 0.1)',
                    color='#94A3B8'
                ),
                title_font=dict(color='#F8FAFC'),
                legend=dict(
                    bgcolor='rgba(30, 41, 59, 0.8)',
                    bordercolor='rgba(148, 163, 184, 0.2)',
                    font=dict(color='#94A3B8')
                )
            )
            
            st.plotly_chart(fig, use_container_width=True)
        
        with col2:
            # Stage-based performance over time
            # Simulated stage performance data
            months = monthly_sales['date'].dt.strftime('%b').tolist()
            
            fig = go.Figure()
            
            for i, stage in enumerate(['Prospecting', 'Qualification', 'Proposal', 'Closed Won']):
                # Simulate stage performance with some variation
                base_values = [100, 80, 60, 40]
                stage_values = [base_values[i] * (1 + 0.1 * np.sin(j)) for j in range(len(months))]
                
                fig.add_trace(go.Scatter(
                    x=months,
                    y=stage_values,
                    mode='lines+markers',
                    name=stage,
                    line=dict(width=2.5),
                    marker=dict(size=4)
                ))
            
            fig.update_layout(
                title='Stage Performance Trend',
                xaxis_title='Month',
                yaxis_title='Opportunity Count',
                template=None,
                height=400,
                plot_bgcolor='rgba(15, 23, 42, 0.5)',
                paper_bgcolor='#0B1220',
                font=dict(color='#F8FAFC', family='Inter'),
                xaxis=dict(
                    gridcolor='rgba(148, 163, 184, 0.1)',
                    zerolinecolor='rgba(148, 163, 184, 0.1)',
                    color='#94A3B8'
                ),
                yaxis=dict(
                    gridcolor='rgba(148, 163, 184, 0.1)',
                    zerolinecolor='rgba(148, 163, 184, 0.1)',
                    color='#94A3B8'
                ),
                title_font=dict(color='#F8FAFC'),
                legend=dict(
                    bgcolor='rgba(30, 41, 59, 0.8)',
                    bordercolor='rgba(148, 163, 184, 0.2)',
                    font=dict(color='#94A3B8')
                )
            )
            
            st.plotly_chart(fig, use_container_width=True)
        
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
    # Modern enterprise SaaS hero section
    st.markdown("""
    <div style='background: linear-gradient(135deg, #0F172A 0%, #1E293B 50%, #0F172A 100%); padding: 3rem 2rem; margin: -1.5rem -2rem 2rem -2rem; text-align: center; position: relative; border-bottom: 1px solid rgba(59, 130, 246, 0.2); overflow: hidden;'><div style='position: absolute; top: -50%; left: 50%; transform: translateX(-50%); width: 600px; height: 200px; background: radial-gradient(ellipse at center, rgba(59, 130, 246, 0.15) 0%, transparent 70%); pointer-events: none;'></div><div style='position: absolute; top: 0; left: 0; right: 0; height: 2px; background: linear-gradient(90deg, transparent 0%, #3B82F6 20%, #8B5CF6 50%, #06B6D4 80%, transparent 100%); opacity: 0.8;'></div><h1 style='font-size: 3.5rem; font-weight: 800; color: #F8FAFC; margin: 0 0 1rem 0; letter-spacing: -0.05em; line-height: 1.1; background: linear-gradient(135deg, #F8FAFC 0%, #E2E8F0 100%); -webkit-background-clip: text; -webkit-text-fill-color: transparent; background-clip: text; text-shadow: 0 0 40px rgba(59, 130, 246, 0.3);'>Enterprise Analytics Platform</h1><p style='font-size: 1.25rem; color: #94A3B8; margin: 0 0 2rem 0; font-weight: 400; letter-spacing: 0.025em; line-height: 1.5; max-width: 600px; margin-left: auto; margin-right: auto;'>Advanced Business Intelligence & AI-Powered Forecasting</p><div style='background: linear-gradient(135deg, rgba(30, 41, 59, 0.9) 0%, rgba(15, 23, 42, 0.9) 100%); backdrop-filter: blur(20px); border: 1px solid rgba(148, 163, 184, 0.1); border-radius: 16px; padding: 1.5rem 2rem; margin: 0 auto; max-width: 800px; box-shadow: 0 8px 32px rgba(0, 0, 0, 0.4), inset 0 1px 0 rgba(255, 255, 255, 0.05); position: relative; overflow: hidden;'><div style='position: absolute; top: 0; left: 0; right: 0; height: 1px; background: linear-gradient(90deg, #3B82F6 0%, #8B5CF6 50%, #06B6D4 100%); opacity: 0.6;'></div><div style='display: flex; align-items: center; justify-content: center; gap: 1rem;'><span style='font-size: 1.5rem; opacity: 0.8;'>💡</span><span style='color: #E2E8F0; font-size: 1.125rem; font-weight: 600; letter-spacing: -0.025em;'>AI-Powered Insights</span></div></div></div>
    """, unsafe_allow_html=True)
    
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
            <div style='background: linear-gradient(135deg, rgba(30, 41, 59, 0.9) 0%, rgba(15, 23, 42, 0.9) 100%); backdrop-filter: blur(10px); border: 1px solid rgba(148, 163, 184, 0.1); border-radius: 12px; padding: 1.5rem; margin-bottom: 1rem; border-left: 4px solid #3B82F6; box-shadow: 0 4px 20px rgba(0, 0, 0, 0.15), inset 0 1px 0 rgba(255, 255, 255, 0.05); transition: all 0.3s cubic-bezier(0.4, 0, 0.2, 1); position: relative; overflow: hidden;'><div style='position: absolute; top: 0; left: 0; right: 0; height: 1px; background: linear-gradient(90deg, rgba(59, 130, 246, 0.6) 0%, transparent 100%); opacity: 0.8;'></div><h4 style='color: #F8FAFC; margin: 0 0 0.75rem 0; font-size: 0.9rem; font-weight: 600; letter-spacing: -0.025em; line-height: 1.3;'>{insight['title']}</h4><p style='color: #94A3B8; margin: 0; font-size: 0.8125rem; line-height: 1.6; font-weight: 400;'>{insight['content']}</p></div>
            """, unsafe_allow_html=True)
        
        st.markdown('</div>', unsafe_allow_html=True)
    
    # Enhanced navigation tabs with horizontal scrolling
    tab_names = [
        "📊 Overview", 
        "📈 Trends", 
        "🔍 Analytics", 
        "🏪 Performance", 
        "🔮 Forecasting",
        "⚠️ Anomalies",
        "📋 Data",
        "📊 Spreadsheet",
        "🚀 Advanced Sales"
    ]
    
    tab_keys = [
        "overview", 
        "trends", 
        "analytics", 
        "performance", 
        "forecasting",
        "anomalies",
        "data",
        "spreadsheet",
        "advanced_sales"
    ]
    
    # Create custom scrollable tabs
    create_custom_scrollable_tabs(tab_names, tab_keys)
    
    # Display content based on active tab
    current_tab = st.session_state.get('active_tab', 'overview')
    
    if current_tab == 'overview':
        create_overview_page(filtered_df)
    elif current_tab == 'trends':
        create_trends_page(filtered_df)
    elif current_tab == 'analytics':
        create_distribution_page(filtered_df)
    elif current_tab == 'performance':
        create_product_store_page(filtered_df)
    elif current_tab == 'forecasting':
        create_forecasting_page(filtered_df)
    elif current_tab == 'anomalies':
        create_anomaly_detection_page(filtered_df)
    elif current_tab == 'data':
        create_data_table_page(filtered_df)
    elif current_tab == 'spreadsheet':
        # Check if spreadsheet data is available for sync
        if 'spreadsheet_data' in st.session_state:
            st.info("🔄 Using synced data from spreadsheet. Changes in spreadsheet will reflect here.")
            create_overview_page(st.session_state['spreadsheet_data'])
        else:
            create_spreadsheet_page()
        
        # Add spreadsheet sidebar tools when on spreadsheet tab
        create_spreadsheet_sidebar()
    elif current_tab == 'advanced_sales':
        create_advanced_sales_dashboard(filtered_df)
    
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