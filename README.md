# 🚀 Enterprise Sales Analytics Platform

A cutting-edge, production-ready business intelligence and analytics solution featuring advanced machine learning forecasting, real-time anomaly detection, and an integrated Excel-style spreadsheet editor with live data synchronization.

## 📋 Project Overview

This enterprise-grade analytics platform transforms raw sales data into actionable business intelligence through advanced ML models, interactive visualizations, and a powerful spreadsheet interface. Built for modern businesses requiring sophisticated data analysis capabilities with seamless data manipulation and real-time insights.

## ✨ Key Features

### 🤖 Advanced Analytics & Machine Learning
- **📈 Sales Forecasting**: ML-powered predictions for 7, 30, and 90-day horizons with confidence intervals
- **⚠️ Anomaly Detection**: Statistical analysis identifying unusual sales patterns and outliers
- **🧠 AI-Powered Insights**: Natural language explanations of key business metrics and trends
- **📊 Model Performance**: Comprehensive metrics (RMSE, MAE, R²) for model validation

### 📊 Interactive Dashboard
- **🎯 Executive Overview**: Real-time KPI cards and performance metrics
- **📈 Trend Analysis**: Multi-dimensional sales trends with seasonality patterns
- **🏪 Performance Analytics**: Store and category performance breakdowns
- **📉 Distribution Analysis**: Statistical visualizations and data distributions

### 📋 Excel-Style Spreadsheet Module
- **📐 Full-Featured Editor**: Excel-like interface with cell editing, formulas, and formatting
- **📁 File Management**: Import/export Excel files (.xlsx, .xls) with formatting preservation
- **🔄 Live Synchronization**: Real-time data sync between spreadsheet and all dashboards
- **🧮 Formula Engine**: Support for arithmetic operations, cell references, and built-in functions
- **📊 Multi-Sheet Support**: Multiple worksheets with professional styling

### 🎨 Professional UI/UX
- **🌙 Dark Theme**: Modern Power BI-inspired enterprise design
- **📱 Responsive Layout**: Optimized for desktop and tablet viewing
- **⚡ High Performance**: Efficient data processing and visualization
- **🔍 Advanced Filtering**: Dynamic date ranges, product categories, and store selections

## 🛠️ Tech Stack

### Core Technologies
- **Python 3.8+**: Primary programming language
- **Streamlit**: Interactive web application framework
- **Pandas**: Data manipulation and analysis
- **NumPy**: Numerical computing and statistical operations

### Machine Learning & Analytics
- **Scikit-Learn**: Machine learning algorithms and model evaluation
- **SciPy**: Statistical analysis and scientific computing
- **RandomForestRegressor**: Advanced ensemble learning for sales forecasting

### Data Visualization
- **Plotly**: Interactive charts and graphs
- **Plotly Graph Objects**: Custom visualizations with enterprise styling

### Spreadsheet & File Processing
- **OpenPyXL**: Excel file manipulation and formatting
- **IO**: File operations and data streaming

## 📦 Installation & Setup

### Prerequisites
- Python 3.8 or higher
- pip package manager
- Git (for cloning)

### Required Libraries
Install the required dependencies using pip:

```bash
pip install streamlit pandas numpy plotly scikit-learn scipy openpyxl
```

Or install from the included requirements file:

```bash
pip install -r requirements.txt
```

### Complete Installation Steps

1. **Clone the repository**
   ```bash
   git clone <repository-url>
   cd portfolio/projects
   ```

2. **Create virtual environment (recommended)**
   ```bash
   python -m venv venv
   
   # Windows
   venv\Scripts\activate
   
   # macOS/Linux
   source venv/bin/activate
   ```

3. **Install dependencies**
   ```bash
   pip install streamlit pandas numpy plotly scikit-learn scipy openpyxl
   ```

4. **Prepare data directory**
   ```bash
   mkdir -p data/raw
   # Place your train.csv file in data/raw/ directory
   ```

## 🚀 Running the Application

### Launch the Streamlit App
```bash
streamlit run dashboard.py
```

### Access the Platform
- Open your web browser and navigate to `http://localhost:8501`
- The application will automatically load with the default dataset

### Alternative Port (if 8501 is occupied)
```bash
streamlit run dashboard.py --server.port 8502
```

## 📊 Usage Guide

### Getting Started
1. **Load Data**: Use the sidebar to upload your CSV file or use the default dataset
2. **Apply Filters**: Select date ranges, product categories, and stores
3. **Navigate Tabs**: Explore different analytics sections using the tab navigation

### Excel Spreadsheet Module
1. **Access**: Click the "📊 Spreadsheet" tab
2. **Import**: Click "📂 Open" to load Excel files or start with a blank sheet
3. **Edit**: Use the formula bar for calculations or edit cells directly
4. **Sync**: Click "🔄 Sync" to synchronize data with all dashboards
5. **Export**: Click "💾 Save" to download your work as an Excel file

### Key Spreadsheet Features
- **Formulas**: Start with `=` for calculations (e.g., `=A1+B1`, `=SUM(A1:A10)`)
- **Cell References**: Use Excel-style references (A1, B2, etc.)
- **Multi-Sheet**: Add/delete sheets using the sheet management controls
- **Formatting**: Apply cell formatting, borders, and colors
- **Validation**: Set data validation rules for cells

### Machine Learning Analytics
1. **Forecasting**: Navigate to "🔮 Forecasting" tab for ML predictions
2. **Anomalies**: Use "⚠️ Anomalies" tab to detect unusual patterns
3. **Insights**: View AI-generated insights at the top of each dashboard

## 📁 Project Structure

```
portfolio/projects/
├── dashboard.py              # Main Streamlit application
├── requirements.txt          # Python dependencies
├── README.md                 # Project documentation
├── data/                     # Data directory
│   └── raw/                  # Raw data files
│       └── train.csv         # Default training dataset
└── .windsurf/                # IDE configuration
    └── workflows/            # Development workflows
```

### Core Components

#### `dashboard.py`
- **Main Application**: Complete Streamlit application with all features
- **Analytics Engine**: ML models, forecasting, and anomaly detection
- **Spreadsheet Module**: Excel-like editor with live synchronization
- **UI Components**: Professional enterprise interface and visualizations

#### Key Classes and Functions
- `SpreadsheetEngine`: Core spreadsheet functionality
- `SpreadsheetWorkbook`: Multi-sheet workbook management
- `train_forecasting_model()`: ML model training pipeline
- `detect_anomalies()`: Statistical anomaly detection
- `generate_insights()`: AI-powered business insights

## 🎯 Business Value & Use Cases

### Enterprise Applications
- **Retail Analytics**: Store performance optimization and inventory planning
- **Sales Forecasting**: Demand prediction and resource allocation
- **Anomaly Detection**: Fraud detection and operational efficiency
- **Executive Reporting**: Real-time KPI dashboards for decision-making

### Data Science Capabilities
- **Time Series Analysis**: Advanced forecasting with confidence intervals
- **Statistical Analysis**: Comprehensive data distribution analysis
- **Machine Learning**: Ensemble methods for accurate predictions
- **Data Visualization**: Interactive charts with professional styling

## 🔧 Advanced Features

### Data Processing
- **Feature Engineering**: Lag features, rolling averages, seasonal decomposition
- **Data Validation**: Automatic data quality checks and error handling
- **Aggregation**: Multiple time aggregation levels (Daily, Weekly, Monthly)
- **Filtering**: Dynamic multi-dimensional data filtering

### Performance Optimization
- **Caching**: Efficient data loading and processing
- **Lazy Loading**: On-demand data processing for large datasets
- **Memory Management**: Optimized data structures for performance
- **Responsive Design**: Smooth user experience with large datasets

## 📸 Screenshots & Demonstrations

> **Note**: To display screenshots properly, create an `images/` directory in the project root and add the following images:
> - `dashboard_overview.png` - Main dashboard view
> - `analytics_view.png` - Analytics and visualizations
> - `spreadsheet_module.png` - Spreadsheet interface
> - `ml_forecasting.png` - ML forecasting features
> - `ui_design.png` - UI design showcase

### 🎯 Main Dashboard Overview
![Dashboard Overview](images/dashboard_overview.png)
*Executive dashboard with real-time KPIs, revenue trends, and AI-powered insights*

### 📊 Analytics & Visualizations
![Analytics View](images/analytics_view.png)
*Interactive analytics with multi-dimensional sales trends and performance metrics*

### 📋 Spreadsheet Integration
![Spreadsheet Module](images/spreadsheet_module.png)
*Excel-style spreadsheet editor with formula support and live data synchronization*

### 🔮 Machine Learning Features
![ML Forecasting](images/ml_forecasting.png)
*Advanced ML-powered forecasting with confidence intervals and anomaly detection*

### 🎨 Modern UI Design
![UI Design](images/ui_design.png)
*Professional dark-themed interface with pill-style navigation and responsive design*

## � Resume-Ready Project Description

**Enterprise Sales Analytics Platform with ML-Powered Forecasting and Integrated Spreadsheet Editor**

Developed a comprehensive business intelligence solution featuring advanced machine learning forecasting, real-time anomaly detection, and an innovative Excel-style spreadsheet interface with live data synchronization. The platform processes sales data through sophisticated ML models (Random Forest, time series analysis) to generate accurate forecasts with confidence intervals and detect anomalies using statistical methods. Implemented a full-featured spreadsheet module supporting Excel file import/export, formula evaluation, and real-time bi-directional data synchronization with analytics dashboards. Built with Python, Streamlit, Scikit-Learn, and Plotly, featuring a professional dark-themed UI with responsive design and enterprise-grade performance optimization. Demonstrates expertise in machine learning, data engineering, full-stack development, and creating production-ready analytics solutions.

**Technical Highlights:**
- ML Pipeline: Feature engineering, ensemble modeling, statistical analysis
- Real-time Data Sync: Bi-directional synchronization between spreadsheet and dashboards
- Excel Integration: Complete file handling with OpenPyXL and formula engine
- Enterprise UI: Professional dark theme with Power BI-inspired design
- Performance: Optimized data processing and caching for large datasets

## 🤝 Contributing

This is a demonstration project showcasing enterprise-grade analytics capabilities. For production deployment, consider:
- Database integration for persistent storage
- User authentication and authorization
- Advanced security measures
- Scalability optimizations
- Additional ML models and algorithms

## 📄 License

This project is for educational and demonstration purposes. Please ensure compliance with data privacy regulations when using with real business data.

## 📞 Support

For questions about implementation, features, or deployment, please refer to the inline code documentation and comments within the `dashboard.py` file.

---

**Built with ❤️ using Python, Streamlit, and Modern ML Technologies**