# 📊 Excel Automation Tool - Sales Report Generator

Automated Excel report generation system that transforms raw sales data into comprehensive multi-sheet reports with analytics.

## 🎯 Purpose

This project demonstrates:
- Excel file automation using Python
- Data processing and analysis with pandas
- Multi-sheet Excel report generation
- Business metrics calculation
- Data aggregation and summarization

## ✨ Features

- **Automated Data Processing**: Load and clean sales data
- **Metric Calculation**: Calculate key business KPIs automatically
- **Multi-Sheet Reports**: Generate comprehensive Excel reports with:
  - Executive summary with key metrics
  - Product performance analysis
  - Regional sales breakdown
  - Raw transaction data
- **Sample Data Generation**: Built-in demo data for testing
- **Flexible Input**: Works with existing Excel files or generates sample data

## 🛠️ Technologies Used

- **Python 3.8+**
- **pandas** - Data manipulation and analysis
- **openpyxl** - Excel file reading and writing

## 📦 Installation

1. Clone this repository:
```bash
git clone https://github.com/yourusername/excel-automation.git
cd excel-automation
```

2. Install dependencies:
```bash
pip install -r requirements.txt
```

## 🚀 Usage

### Quick Start (Sample Data)

```bash
python main.py
```

This generates a report with 100 sample sales transactions.

### Using Your Own Data

```python
from main import SalesReportGenerator

# Process your Excel file
generator = SalesReportGenerator(input_file='your_sales_data.xlsx')
generator.run()
```

### Input Data Format

Your Excel file should contain these columns:
- `Date` - Transaction date
- `Transaction_ID` - Unique transaction identifier
- `Product` - Product name
- `Category` - Product category
- `Quantity` - Number of items sold
- `Unit_Price` - Price per unit
- `Total_Amount` - Total transaction value
- `Region` - Sales region
- `Sales_Rep` - Sales representative ID

## 📁 Output

Reports are saved in the `reports/` directory:

```
reports/
└── sales_report_20260205_143500.xlsx
```

### Report Structure

The generated Excel file contains 4 sheets:

#### 1. Summary
Key business metrics:
- Total Sales Revenue
- Average Transaction Value
- Total Number of Transactions
- Total Items Sold
- Best Selling Product
- Top Performing Region
- Date Range

#### 2. Product Analysis
Per-product breakdown:
- Total Quantity Sold
- Total Revenue
- Number of Sales
- Average Sale Value

#### 3. Regional Analysis
Regional performance:
- Total Revenue by Region
- Number of Transactions
- Total Items Sold

#### 4. Raw Data
Complete transaction log with all original data.

## 💼 Use Cases

- **E-commerce Analytics**: Automated daily/weekly sales reports
- **Inventory Management**: Track product performance
- **Sales Team Reporting**: Regional and rep performance analysis
- **Executive Dashboards**: Quick KPI snapshots
- **Data Migration**: Clean and structure legacy sales data

## 🔧 Customization

Easily extend the script to:
- Add custom metrics
- Create additional analysis sheets
- Implement data validation
- Add charts and visualizations
- Schedule automated report generation

### Example: Custom Metric

```python
def calculate_custom_metric(self, df):
    # Your custom business logic
    return df['Total_Amount'].sum() / df['Quantity'].sum()
```

## 📈 Sample Output

```
==================================================
KEY METRICS:
==================================================
Total Sales: $125,450.00
Average Transaction: $1,254.50
Total Transactions: 100
Total Items Sold: 542
Best Selling Product: Laptop
Top Region: North
Date Range: 2025-11-06 to 2026-02-05
==================================================
```

## 🎓 Learning Value

This project teaches:
- DataFrame operations in pandas
- Excel I/O with openpyxl
- Data aggregation techniques
- Report generation workflows
- Object-oriented Python design

## 📄 License

MIT License - Free to use for portfolio and commercial purposes.

## 👤 Author

Portfolio demonstration project showcasing Python Excel automation skills.

---

**Built with Python 🐍 | Powered by pandas 🐼**
