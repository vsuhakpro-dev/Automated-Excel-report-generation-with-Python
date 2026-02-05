"""
Excel Automation Tool - Sales Report Generator
==============================================
Automates the process of generating sales reports from raw data.
Demonstrates Excel file manipulation and data processing skills.

Author: Portfolio Demo
Purpose: Showcase Excel automation and data analysis capabilities
"""

import pandas as pd
from datetime import datetime, timedelta
import os
import random


class SalesReportGenerator:
    """
    Automates sales report generation from raw transaction data.
    """
    
    def __init__(self, input_file=None):
        """
        Initialize the report generator.
        
        Args:
            input_file (str): Path to input Excel file
        """
        self.input_file = input_file
        self.output_dir = 'reports'
        os.makedirs(self.output_dir, exist_ok=True)
    
    def generate_sample_data(self, num_records=100):
        """
        Generate sample sales data for demonstration.
        
        Args:
            num_records (int): Number of sample records to generate
            
        Returns:
            pd.DataFrame: Sample sales data
        """
        print(f"Generating {num_records} sample sales records...")
        
        products = ['Laptop', 'Mouse', 'Keyboard', 'Monitor', 'Headphones', 
                   'Webcam', 'USB Drive', 'Cable', 'Adapter', 'Dock']
        categories = ['Electronics', 'Accessories', 'Peripherals']
        regions = ['North', 'South', 'East', 'West', 'Central']
        
        data = []
        start_date = datetime.now() - timedelta(days=90)
        
        for i in range(num_records):
            date = start_date + timedelta(days=random.randint(0, 90))
            product = random.choice(products)
            quantity = random.randint(1, 20)
            unit_price = random.randint(10, 500)
            
            record = {
                'Date': date.strftime('%Y-%m-%d'),
                'Transaction_ID': f'TXN{1000 + i}',
                'Product': product,
                'Category': random.choice(categories),
                'Quantity': quantity,
                'Unit_Price': unit_price,
                'Total_Amount': quantity * unit_price,
                'Region': random.choice(regions),
                'Sales_Rep': f'Rep_{random.randint(1, 10)}'
            }
            data.append(record)
        
        df = pd.DataFrame(data)
        print(f"✓ Generated {len(df)} records")
        return df
    
    def load_data(self, filepath=None):
        """
        Load sales data from Excel file.
        
        Args:
            filepath (str): Path to Excel file
            
        Returns:
            pd.DataFrame: Loaded data
        """
        if filepath is None:
            filepath = self.input_file
        
        if filepath and os.path.exists(filepath):
            print(f"Loading data from {filepath}...")
            df = pd.read_excel(filepath)
            print(f"✓ Loaded {len(df)} records")
            return df
        else:
            print("No input file found. Generating sample data...")
            return self.generate_sample_data()
    
    def calculate_metrics(self, df):
        """
        Calculate key business metrics.
        
        Args:
            df (pd.DataFrame): Sales data
            
        Returns:
            dict: Calculated metrics
        """
        print("\nCalculating metrics...")
        
        metrics = {
            'Total_Sales': df['Total_Amount'].sum(),
            'Average_Transaction': df['Total_Amount'].mean(),
            'Total_Transactions': len(df),
            'Total_Items_Sold': df['Quantity'].sum(),
            'Best_Selling_Product': df.groupby('Product')['Quantity'].sum().idxmax(),
            'Top_Region': df.groupby('Region')['Total_Amount'].sum().idxmax(),
            'Date_Range': f"{df['Date'].min()} to {df['Date'].max()}"
        }
        
        print("✓ Metrics calculated")
        return metrics
    
    def create_summary_report(self, df):
        """
        Create summary report with aggregated data.
        
        Args:
            df (pd.DataFrame): Sales data
            
        Returns:
            pd.DataFrame: Summary report
        """
        print("\nCreating summary report...")
        
        # Product summary
        product_summary = df.groupby('Product').agg({
            'Quantity': 'sum',
            'Total_Amount': 'sum',
            'Transaction_ID': 'count'
        }).rename(columns={
            'Quantity': 'Total_Quantity',
            'Total_Amount': 'Total_Revenue',
            'Transaction_ID': 'Number_of_Sales'
        })
        
        product_summary['Average_Sale_Value'] = (
            product_summary['Total_Revenue'] / product_summary['Number_of_Sales']
        ).round(2)
        
        product_summary = product_summary.sort_values('Total_Revenue', ascending=False)
        
        print(f"✓ Summary created for {len(product_summary)} products")
        return product_summary
    
    def create_regional_report(self, df):
        """
        Create regional sales breakdown.
        
        Args:
            df (pd.DataFrame): Sales data
            
        Returns:
            pd.DataFrame: Regional report
        """
        print("\nCreating regional report...")
        
        regional_summary = df.groupby('Region').agg({
            'Total_Amount': 'sum',
            'Transaction_ID': 'count',
            'Quantity': 'sum'
        }).rename(columns={
            'Total_Amount': 'Total_Revenue',
            'Transaction_ID': 'Number_of_Transactions',
            'Quantity': 'Total_Items_Sold'
        })
        
        regional_summary = regional_summary.sort_values('Total_Revenue', ascending=False)
        
        print(f"✓ Regional report created for {len(regional_summary)} regions")
        return regional_summary
    
    def export_report(self, df, metrics, product_summary, regional_summary):
        """
        Export comprehensive report to Excel with multiple sheets.
        
        Args:
            df (pd.DataFrame): Raw sales data
            metrics (dict): Calculated metrics
            product_summary (pd.DataFrame): Product summary
            regional_summary (pd.DataFrame): Regional summary
            
        Returns:
            str: Path to exported file
        """
        timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
        filename = f'sales_report_{timestamp}.xlsx'
        filepath = os.path.join(self.output_dir, filename)
        
        print(f"\nExporting report to {filepath}...")
        
        with pd.ExcelWriter(filepath, engine='openpyxl') as writer:
            # Summary sheet with metrics
            metrics_df = pd.DataFrame([metrics]).T
            metrics_df.columns = ['Value']
            metrics_df.to_excel(writer, sheet_name='Summary', index=True)
            
            # Product analysis
            product_summary.to_excel(writer, sheet_name='Product_Analysis', index=True)
            
            # Regional analysis
            regional_summary.to_excel(writer, sheet_name='Regional_Analysis', index=True)
            
            # Raw data
            df.to_excel(writer, sheet_name='Raw_Data', index=False)
        
        print(f"✓ Report exported successfully!")
        print(f"  Location: {filepath}")
        return filepath
    
    def run(self):
        """
        Main execution method - generate complete sales report.
        """
        print("\n" + "="*60)
        print("SALES REPORT GENERATOR")
        print("="*60 + "\n")
        
        # Load or generate data
        df = self.load_data()
        
        # Calculate metrics
        metrics = self.calculate_metrics(df)
        
        # Create summaries
        product_summary = self.create_summary_report(df)
        regional_summary = self.create_regional_report(df)
        
        # Display key metrics
        print("\n" + "-"*60)
        print("KEY METRICS:")
        print("-"*60)
        for key, value in metrics.items():
            print(f"{key.replace('_', ' ').title()}: {value}")
        print("-"*60)
        
        # Export report
        filepath = self.export_report(df, metrics, product_summary, regional_summary)
        
        print("\n" + "="*60)
        print("REPORT GENERATION COMPLETE!")
        print("="*60 + "\n")
        
        return filepath


def main():
    """
    Example usage of the SalesReportGenerator.
    """
    # Generate report with sample data
    generator = SalesReportGenerator()
    generator.run()
    
    # Or use with existing Excel file:
    # generator = SalesReportGenerator(input_file='your_sales_data.xlsx')
    # generator.run()


if __name__ == "__main__":
    main()
