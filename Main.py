import pandas as pd
import matplotlib.pylab as plt

file_input = 'Analysis/Retail_sales.csv'
df = pd.read_csv(file_input)


output_file = 'Product/Outcome.xlsx'
with pd.ExcelWriter(output_file, engine='xlsxwriter') as writer:
    # Net Value column generation
    df['net_value'] = (df['Sales Revenue (USD)'] - df['Marketing Spend (USD)'])

    # Sheets and Sheets Generation
    df.to_excel(writer, sheet_name='RAW')
    pd.DataFrame().to_excel(writer, sheet_name='DA')

    # Frameworks
    workbook = writer.book
    worksheet = writer.sheets['DA']

    # Loop Fix Cells
    loop_cells = [{'num_format1': '$#,##0.00', 'position': 'A1:G7'},
                  {'num_format1': '$#,##0.00', 'position': 'A7:B11'},
                  {'num_format1': '0.00%', 'position': 'A13:B26'},
                  {'num_format1': '0.00%', 'position': 'B26:B30'},
                  {'num_format1': '$0.00', 'position': 'A33:B37'},
                  {'num_format1': '0.00', 'position': 'F10:G14'},
                  {'num_format1': '$#,##0.00', 'position': 'F16:I24'},
                  {'num_format1': '$#,##0.00', 'position': 'G25:H32'},
                  {'num_format1': 'yyyy-mm-dd', 'position': 'E25:F32'}]

    for item in loop_cells:
        result = workbook.add_format(
            {'bold': True, 'align': 'center', 'border': 1, 'num_format': item['num_format1']})
        worksheet.conditional_format(
            item['position'], {'type': 'no_blanks', 'format': result})

    # Pandaas formulas
    # Do weekends bring more revenue than weekens?
    weekens_revenue = df[df['Day of the Week'].isin(
        ['Saturday', 'Sunday'])]['Sales Revenue (USD)'].sum()

    week_revenue = df[df['Day of the Week'].isin(
        ['Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday'])]['Sales Revenue (USD)'].sum()

    # How much total revenue did the company make in January vs February?
    df['Date'] = pd.to_datetime(df['Date'])
    january_revenue = df[df['Date'].dt.month.isin(
        [1])]['Sales Revenue (USD)'].sum()

    february_revenue = df[df['Date'].dt.month.isin(
        [2])]['Sales Revenue (USD)'].sum()

    # Transaction who lost money or made less than $500
    lost_money = df['net_value'] < 500
    bad_sales_by_day = df[lost_money]['Day of the Week'].value_counts()

    total_sales_by_day = df['Day of the Week'].value_counts()

    failure_rate = (bad_sales_by_day /
                    total_sales_by_day).sort_values(ascending=False)

    failure_rate.to_excel(writer, sheet_name='DA', startrow=14, startcol=0)

    # Products with 15% discount or higher who sold 5 items or higher
    discount_percentage = df['Discount Percentage'] >= 15
    discount_number = df['Units Sold'] >= 5
    products_chart = df[(discount_percentage) & (discount_number)]
    total_sum = products_chart['Units Sold'].sum()
    products_chart = products_chart.groupby(
        'Discount Percentage')['Units Sold'].sum()
    division = (products_chart / total_sum)

    division.to_excel(writer, sheet_name='DA', startrow=26, startcol=0)

    # Marketing spend return of investment
    zero_filter = df['Marketing Spend (USD)'] > 0

    marketing_days = df[zero_filter].copy()

    marketing_days['ROI_Multiplier'] = marketing_days['Sales Revenue (USD)'] / \
        marketing_days['Marketing Spend (USD)']

    final_average_roi = marketing_days['ROI_Multiplier'].mean()

    # Specific Region transactions
    specific_transactions = df[df['Store Location'].isin(
        ['Canada', 'Australia', 'Italy'])]

    region_transactions = specific_transactions.groupby(
        'Store Location')['Sales Revenue (USD)'].sum()

    region_transactions.to_excel(
        writer, sheet_name='DA', startrow=2, startcol=5)

    # Holiday Impact Analysis
    true_analysis = df['Holiday Effect'] == True
    filtered_df = df[true_analysis]
    true_mean = filtered_df['Units Sold'].mean()

    false_analysils = df['Holiday Effect'] == False
    false_filtered = df[false_analysils]
    false_mean = false_filtered['Units Sold'].mean()

    # Product Categories Minumin Maximum and Average
    filter_df = df.groupby('Product Category')['Sales Revenue (USD)'].agg([
        'min', 'max', 'mean'])

    filter_df.to_excel(writer, sheet_name='DA', startrow=16, startcol=5)

    # Top 5 Transaction Dates and Locations
    dates_location = df.groupby(
        ['Date', 'Store Location'])['Sales Revenue (USD)'].sum().sort_values(ascending=False).head(5)

    dates_location.to_excel(writer, sheet_name='DA', startrow=25, startcol=5)

    # Loops titles
    title_loop = [
        {'range': 'A2:B2',
            'header': 'Income Comparison: Weekend vs Week Total Income (Gross Revenue)'},
        {'range': 'A8:B8',
            'header': 'Total Income Specific Months (Gross Revenue)'},
        {'range': 'A14:B14',
            'header': 'Percentage of Sales Under 500 USD (Net Value)'},
        {'range': 'A26:B26',
            'header': 'Impact of Discount Percentage on Sales Volume (+5 Products)'},
        {'range': 'F2:G2',
            'header': 'Total Sales Revenue For Selected Countries (Gross Revenue)'},
        {'range': 'F10:G10', 'header': 'Performance: Holidays VS Regular Days'},
        {'range': 'A33:B33',
            'header': 'Blended Revenue per Advertising Dollar (ROI)'},
        {'range': 'F16:I16',
            'header': 'Product Category Statistics (Gross Revenue)'},
        {'range': 'F25:H25', 'header': 'Top 5 Transactions: Date, Location and Gross Revenue'}]

    for label in title_loop:
        worksheet.merge_range(
            label['range'], label['header'])

    # Loop Writes and titles
    write_title = [{'row': 2, 'col1': 0, 'col2': 1, 'title': 'Weekend Income(Saturday-Sunday)', 'variable': weekens_revenue},
                   {'row': 3, 'col1': 0, 'col2': 1,
                   'title': 'Week income(Monday-Friday)', 'variable': week_revenue},
                   {'row': 8, 'col1': 0, 'col2': 1,
                   'title': 'Total Revenue in January', 'variable': january_revenue},
                   {'row': 9, 'col1': 0, 'col2': 1,
                   'title': 'Total Revenue in February', 'variable': february_revenue},
                   {'row': 10, 'col1': 5, 'col2': 6,
                   'title': 'Average Units Sold(Holiday Effect)', 'variable': true_mean},
                   {'row': 11, 'col1': 5, 'col2': 6,
                   'title': 'Average Units Sold(No Holiday Effect)', 'variable': false_mean},
                   {'row': 33, 'col1': 0, 'col2': 1, 'title': 'ROI', 'variable': final_average_roi}]

    for data in write_title:
        worksheet.write(data['row'], data['col1'], data['title'])
        worksheet.write(data['row'], data['col2'], data['variable'])

    # DashBoard Title
    dashboard_title = workbook.add_format(
        {'bold': True, 'align': 'center', 'bg_color': "#12C4C7", 'font_size': 16})
    worksheet.merge_range(
        'A1:Z1', 'Retail Sales & Marketing Performance Dashboard', dashboard_title)
    worksheet.hide_gridlines(2)
    worksheet.autofit()
