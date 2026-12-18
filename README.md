# Retail Sales & Customer Analytics Dashboard | Power BI

## Project Overview
Developed an interactive Retail Sales & Customer Analytics Dashboard using Microsoft Power BI to analyse sales performance, customer behaviour, product performance, and business profitability. The project transforms raw retail data into meaningful insights through data cleaning, data modelling, DAX calculations, and interactive visualizations.

## Key Features
- **Sales KPIs:** Total Sales, Total Orders, Total Customers, Total Products, and Total Quantity Sold.
- **Sales Analysis:** Analyse sales by product category, subcategory, city, and month.
- **Customer Analytics:** Understand customer segments and their contribution to revenue.
- **Payment Analysis:** Explore sales distribution across different payment methods.
- **Profitability Analysis:** Calculate Total Cost, Total Profit, and Profit Margin.
- **Time Intelligence:** Compare current-period sales with previous-period sales and calculate Sales Growth.
- **Interactive Filtering:** Use slicers for Order Date, City, Category, and Payment Method.

## Tools & Technologies
- Microsoft Power BI
- Power Query (Data Cleaning and Transformation)
- DAX (Data Analysis Expressions)
- Data Modelling and Relationships
- Microsoft Excel

## Data Model
The project uses four interconnected tables:
- Customers
- Products
- Orders
- Order Items

Established one-to-many relationships to analyse customer, product, order, and sales data effectively.

## Key Learning Outcomes
- Performed data cleaning and transformation using Power Query.
- Created relationships between multiple tables.
- Developed calculated measures using DAX.
- Applied time-intelligence functions for sales comparisons.
- Designed interactive dashboards to support business decision-making.

## Business Objective
To help retail businesses monitor sales performance, understand customer purchasing patterns, identify profitable product categories, and make data-driven business decisions.

## Monthly Sales Forecast
The repository also includes a Python forecasting script that reads the Excel workbook, combines order items with order dates, and forecasts monthly fulfilled sales. It excludes cancelled and returned orders and uses a ridge-regression model with a time trend and annual-cycle features.

Run the forecast with Python 3.10 or later (no additional packages required):

```bash
python sales_forecast.py
```

By default, this writes the next three months of predictions to `sales_forecast.csv`. You can choose a different workbook, forecast horizon, or output path with `--input`, `--horizon`, and `--output`. The CSV includes walk-forward validation error metrics; you can import it into Power BI to visualize predictions alongside the historical sales.

The sample workbook contains only 12 months of orders. The model reports a short-history warning because a single year is not enough to validate annual seasonality or make reliable long-range forecasts. Collect multiple years of monthly sales before using predictions for business planning. Run the focused tests with `python -m unittest test_sales_forecast.py`.
