# Power BI ERP Data Automation

End-to-end Python ETL pipeline that transforms messy ERP Excel 
files into a clean interactive Power BI dashboard.

## Project Overview
Delivered for a German client managing spend data across 7 companies.

## Features
- Auto-detects 3 different ERP file formats
- Processes 25+ files per month automatically
- 62M+ EUR spend tracked across 7 companies
- 1,500+ manufacturers across 2024 & 2025
- Interactive Power BI dashboard with KPIs

## Dashboard Includes
- MoM Growth % KPI
- Current & Previous Month Spend
- Monthly spend trend (line chart)
- Spend by company (bar chart)
- Manufacturer x Company matrix table
- Interactive company filter

## Tech Stack
- Python
- Pandas
- OpenPyXL
- Power BI

## Usage
pip install -r requirements.txt
python transform_pipeline.py --force

## Output
master_spend.xlsx — cleaned master dataset
Power BI dashboard with live filters
