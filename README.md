# Data Cleaning & Reporting Automation

A Python script that cleans a messy sales dataset and automatically
generates an Excel file and a PDF report with charts.

## What it does
- Removes bracketed text from client names and standardises case
- Trims extra spaces and fixes name capitalisation
- Splits Department_Region into two columns
- Standardises mixed date formats
- Removes duplicate rows
- Fills missing values with N/A
- Calculates profit margin safely (errors become N/A)
- Exports formatted Excel, a cleaning log, summary tables and charts
- Creates a PDF report with key numbers and 5 charts

## How to run
pip install pandas openpyxl matplotlib
python clean_and_report.py messy_sales_data.xlsx

## Files
- clean_and_report.py : main automation script
- messy_sales_data.xlsx : sample raw data
- cleaned_data.xlsx : cleaned output
- report.pdf : automated visual report
- chart_*.png : generated charts

## Tools
Python, pandas, matplotlib, openpyxl
