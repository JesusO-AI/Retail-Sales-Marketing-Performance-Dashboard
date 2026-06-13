# Retail Sales and Marketing Dashboard 

# Retail Sales Marketing Dashboard

Python project that processes retail sales data from different locations and generates an Excel dashboard with valuable business insights using Pandas and XlsxWriter.

## How to Run the Dashboard

To run the project and generate the dashboard, follow these steps:

## 1. Project Layout

Ensure your local project structure matches the following setup:

- main.py (Core data processing script)
- Analysis/Retail_sales.csv
- Product/ (Target directory where the spreadsheet and dashboard are generated)

## Execution

Run the pipeline from the terminal:

```bash
python main.py
```

Once execution is complete, a fully formatted spreadsheet named `Outcome.xlsx`, along with insight charts, will be automatically generated inside the target directory.

## Data Analysis Findings

- Sliced revenue data to calculate the Weekend vs. Weekday Gross Revenue split and identify high-traffic patterns.
- Analyzed monthly performance by comparing January and February sales across multiple years to understand short-term growth trends.
- Created a low-value order metric for transactions under $500 to identify low-margin sales, support pricing decisions, and improve profitability.
- Grouped discount levels (15%+) to evaluate how discounts affect sales volume and customer sensitivity.
- Calculated overall marketing ROI to measure how effectively advertising spend converts into revenue.
- Filtered sales by country to compare performance across key international markets such as Canada, Australia, and Italy.
- Compared holiday vs. regular-day sales to understand the impact of seasonal events on demand.
- Analyzed product categories using minimum, maximum, and average values to understand transaction behavior and outliers.
- Extracted the top 5 highest-value transactions by date and location to identify VIP customers and high-value opportunities.

## Tech Stack and Libraries Used

- Python (Core Language)
- Pandas (Data Manipulation, Grouping, and Aggregation)
- XlsxWriter (Excel Spreadsheet Design, Formatting, Borders, and Conditional Formatting)