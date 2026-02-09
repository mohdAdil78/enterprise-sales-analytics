import pandas as pd
import matplotlib.pyplot as plt
import seaborn as sns
import numpy as np
from datetime import datetime

# Set style for better visualizations
plt.style.use('seaborn-v0_8')
sns.set_palette("husl")

def load_data():
    """Load the training data with proper date parsing"""
    df = pd.read_csv("data/raw/train.csv", parse_dates=["date"])
    return df

def plot_sales_trend(df):
    """Plot average daily sales trend over time"""
    plt.figure(figsize=(15, 6))
    
    # Calculate daily average sales
    daily_sales = df.groupby('date')['sales'].mean().reset_index()
    
    plt.plot(daily_sales['date'], daily_sales['sales'], linewidth=1.5, alpha=0.8)
    plt.title('Average Daily Sales Trend Over Time', fontsize=16, fontweight='bold')
    plt.xlabel('Date', fontsize=12)
    plt.ylabel('Average Sales', fontsize=12)
    plt.grid(True, alpha=0.3)
    plt.xticks(rotation=45)
    plt.tight_layout()
    plt.show()

def plot_sales_by_family(df):
    """Plot average sales by product family"""
    plt.figure(figsize=(15, 8))
    
    # Calculate average sales by family
    family_sales = df.groupby('family')['sales'].mean().sort_values(ascending=False)
    
    # Create bar plot
    bars = plt.bar(range(len(family_sales)), family_sales.values)
    plt.title('Average Sales by Product Family', fontsize=16, fontweight='bold')
    plt.xlabel('Product Family', fontsize=12)
    plt.ylabel('Average Sales', fontsize=12)
    plt.xticks(range(len(family_sales)), family_sales.index, rotation=45, ha='right')
    
    # Add value labels on bars
    for i, bar in enumerate(bars):
        height = bar.get_height()
        plt.text(bar.get_x() + bar.get_width()/2., height,
                f'{height:.1f}', ha='center', va='bottom', fontsize=8)
    
    plt.grid(True, alpha=0.3, axis='y')
    plt.tight_layout()
    plt.show()

def plot_sales_distribution(df):
    """Plot sales distribution with histogram and KDE"""
    plt.figure(figsize=(12, 6))
    
    # Filter out zero sales for better visualization
    sales_data = df[df['sales'] > 0]['sales']
    
    plt.subplot(1, 2, 1)
    plt.hist(sales_data, bins=50, alpha=0.7, density=True, edgecolor='black')
    plt.title('Sales Distribution (Histogram)', fontsize=14, fontweight='bold')
    plt.xlabel('Sales', fontsize=12)
    plt.ylabel('Density', fontsize=12)
    plt.grid(True, alpha=0.3)
    
    plt.subplot(1, 2, 2)
    sns.kdeplot(sales_data, fill=True, alpha=0.7)
    plt.title('Sales Distribution (KDE)', fontsize=14, fontweight='bold')
    plt.xlabel('Sales', fontsize=12)
    plt.ylabel('Density', fontsize=12)
    plt.grid(True, alpha=0.3)
    
    plt.tight_layout()
    plt.show()

def plot_promotion_impact(df):
    """Plot impact of promotions on sales using box plot"""
    plt.figure(figsize=(10, 6))
    
    # Create promotion categories
    df['promotion_category'] = df['onpromotion'].apply(lambda x: 'On Promotion' if x > 0 else 'No Promotion')
    
    # Create box plot
    sns.boxplot(data=df, x='promotion_category', y='sales', showfliers=False)
    plt.title('Impact of Promotions on Sales', fontsize=16, fontweight='bold')
    plt.xlabel('Promotion Status', fontsize=12)
    plt.ylabel('Sales', fontsize=12)
    plt.grid(True, alpha=0.3)
    
    # Add summary statistics
    promo_stats = df.groupby('promotion_category')['sales'].agg(['mean', 'median']).round(2)
    print("\nPromotion Impact Statistics:")
    print(promo_stats)
    
    plt.tight_layout()
    plt.show()

def create_correlation_heatmap(df):
    """Create correlation heatmap for numeric features"""
    plt.figure(figsize=(10, 8))
    
    # Select numeric columns
    numeric_cols = ['sales', 'onpromotion', 'store_nbr']
    correlation_matrix = df[numeric_cols].corr()
    
    sns.heatmap(correlation_matrix, annot=True, cmap='coolwarm', center=0, 
                square=True, fmt='.2f', cbar_kws={'label': 'Correlation'})
    plt.title('Correlation Heatmap', fontsize=16, fontweight='bold')
    plt.tight_layout()
    plt.show()

def print_summary_statistics(df):
    """Print basic summary statistics"""
    print("=" * 60)
    print("STORE SALES FORECASTING - EXPLORATORY DATA ANALYSIS")
    print("=" * 60)
    
    print(f"\nDataset Shape: {df.shape}")
    print(f"Date Range: {df['date'].min()} to {df['date'].max()}")
    print(f"Number of Stores: {df['store_nbr'].nunique()}")
    print(f"Number of Product Families: {df['family'].nunique()}")
    
    print("\nSales Statistics:")
    print(df['sales'].describe().round(2))
    
    print("\nPromotion Statistics:")
    promo_pct = (df['onpromotion'] > 0).mean() * 100
    print(f"Percentage of items on promotion: {promo_pct:.2f}%")
    
    print("\nTop 10 Product Families by Average Sales:")
    top_families = df.groupby('family')['sales'].mean().sort_values(ascending=False).head(10)
    for family, sales in top_families.items():
        print(f"  {family}: {sales:.2f}")
    
    print("=" * 60)

def main():
    """Main function to run all EDA visualizations"""
    # Load data
    print("Loading data...")
    df = load_data()
    
    # Print summary statistics
    print_summary_statistics(df)
    
    # Create visualizations
    print("\nGenerating visualizations...")
    
    print("1. Sales trend over time...")
    plot_sales_trend(df)
    
    print("2. Sales by product family...")
    plot_sales_by_family(df)
    
    print("3. Sales distribution...")
    plot_sales_distribution(df)
    
    print("4. Promotion impact...")
    plot_promotion_impact(df)
    
    print("5. Correlation heatmap...")
    create_correlation_heatmap(df)
    
    print("\nEDA completed successfully!")

if __name__ == "__main__":
    main()
