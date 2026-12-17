# superstore-sales-analysis
Excel-based analysis of retail superstore sales data to identify yearly sales trends, business performance, and key insights.

# Superstore Sales Analysis Using Microsoft Excel

1. Project Overview

This project focuses on analysing retail superstore sales data using Microsoft Excel. The objective is to clean the dataset, analyse yearly sales performance, identify trends, and generate meaningful business insights through Pivot Tables and Charts.

 2. Project Objectives

- Clean and prepare raw sales data.
- Analyse year-wise sales performance.
- Calculate year-over-year sales growth.
- Compare sales and profit using Pivot Tables.
- Visualize sales performance using charts.
- Identify important business trends.

 3. Dataset

Dataset: Sample Superstore Sales Dataset

Source: [Kaggle - Superstore Dataset](https://www.kaggle.com/datasets/vivek468/superstore-dataset-final)

The dataset contains retail sales information, including:
- Order ID
- Order Date
- Ship Date
- Customer Details
- Product Category
- Region
- Sales
- Quantity
- Discount
- Profit

4. Tools and Technologies

- Microsoft Excel
- Excel Tables
- Excel Formulas
- Pivot Tables
- Pivot Charts
- Data Visualization

 5. Data Cleaning and Preparation

The following data preparation steps were performed:

1. Imported the original CSV dataset into Microsoft Excel.
2. Saved a working copy as an Excel Workbook (.xlsx).
3. Converted the dataset into an Excel Table using Ctrl + T.
4. Checked for blank cells using Go To Special → Blanks.
5. No blank cells were found.
6. Checked and removed one duplicate record using Remove Duplicates.
7. Preserved the Row ID column while checking duplicate records.
8. Verified the Order Date and Ship Date columns.
9. Created additional columns for Order Month and Order Year.

Final Dataset:
- Original data rows: 9,994
- Blank cells found: 0
- Duplicate records removed: 1
- Final data rows: 9,993

 6. Excel Formulas Used

 A. Extract Order Month

Formula:

`=TEXT([@[Order Date]],"mmm")`

Purpose: Extracts the month abbreviation from the Order Date column.

Example: 11/08/2016 → Nov

 B. Extract Order Year

Formula:

`=YEAR([@[Order Date]])`

Purpose: Extracts the year from the Order Date column.

Example: 11/08/2016 → 2016

 C. Calculate Year-over-Year Sales Growth

Formula:

`=(Current Year Sales - Previous Year Sales) / Previous Year Sales`

Excel example:

`=(B5-B4)/B4`

Purpose: Calculates the percentage increase or decrease in sales compared with the previous year.

The result was formatted as a percentage using Excel's Percentage Number Format.

 7. Data Analysis Using Pivot Tables

Created Pivot Tables to summarize sales performance.

Year-wise Sales Analysis
- Order Year added to Rows.
- Sales added to Values.
- Profit added to Values for additional performance comparison.

Sales Growth Analysis
- Calculated year-over-year sales growth.
- Compared annual sales performance.

 8. Data Visualization

Created a Clustered Column PivotChart to visualize yearly sales performance.

Chart formatting included:
- Chart title: Year-wise Sales
- Data Labels
- Custom Number Format
- Sales values displayed in thousands (K).

 9. Key Business Insights

| Year | Approximate Sales |
|---|---:|
| 2014 | $484K |
| 2015 | $471K |
| 2016 | $609K |
| 2017 | $733K |

Observations:

- Sales decreased by approximately 2.8% in 2015.
- Sales increased by approximately 29.5% in 2016.
- Sales increased by approximately 20.4% in 2017.
- 2017 recorded the highest annual sales performance.

 10. Project Files

- `README.md` – Project documentation.
- `Superstore_cleaned.xlsx` – Cleaned dataset and Excel analysis.

 11. Future Enhancements

- Perform advanced sales analysis using SQL.
- Build interactive dashboards using Power BI.
- Perform deeper regional and product category analysis.
- Develop additional business recommendations.

 12. Conclusion

This project provided practical experience in data cleaning, Excel formulas, Pivot Tables, sales growth calculations, and data visualization. It demonstrates how Microsoft Excel can be used to transform raw retail data into meaningful business insights.
