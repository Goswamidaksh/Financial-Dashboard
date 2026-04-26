import xlsxwriter
import random
import datetime

def create_financial_dashboard():
    # Create an new Excel file and add a worksheet.
    workbook = xlsxwriter.Workbook('Financial_Dashboard.xlsx')
    worksheet = workbook.add_worksheet('Dashboard')
    data_sheet = workbook.add_worksheet('Raw Data')

    # Add formats
    header_format = workbook.add_format({
        'bold': True, 'font_color': 'white', 'bg_color': '#1f497d',
        'border': 1, 'align': 'center', 'valign': 'vcenter'
    })
    
    currency_format = workbook.add_format({'num_format': '$#,##0.00'})
    date_format = workbook.add_format({'num_format': 'yyyy-mm-dd'})
    
    title_format = workbook.add_format({
        'bold': True, 'font_size': 24, 'font_color': '#1f497d', 'align': 'left'
    })

    # --- GENERATE RAW DATA ---
    headers = ['Date', 'Region', 'Product', 'Revenue', 'Cost', 'Profit']
    for col_num, header in enumerate(headers):
        data_sheet.write(0, col_num, header, header_format)

    regions = ['North America', 'Europe', 'Asia Pacific', 'Latin America']
    products = ['Enterprise License', 'Cloud Storage', 'Consulting Services', 'Hardware']
    
    start_date = datetime.date(2023, 1, 1)
    
    # Generate 100 rows of mock data
    for row in range(1, 101):
        d = start_date + datetime.timedelta(days=random.randint(0, 365))
        region = random.choice(regions)
        product = random.choice(products)
        revenue = random.uniform(5000, 50000)
        cost = revenue * random.uniform(0.3, 0.7)
        profit = revenue - cost
        
        data_sheet.write_datetime(row, 0, d, date_format)
        data_sheet.write(row, 1, region)
        data_sheet.write(row, 2, product)
        data_sheet.write(row, 3, revenue, currency_format)
        data_sheet.write(row, 4, cost, currency_format)
        data_sheet.write(row, 5, profit, currency_format)

    # --- CREATE DASHBOARD ---
    worksheet.hide_gridlines(2)
    worksheet.write('B2', 'Corporate Financial Performance Dashboard', title_format)
    worksheet.write('B3', 'Confidential - Generated Automatically for ACME Corp.')
    
    # Create Data for Charts using formulas pointing to Raw Data
    worksheet.write('B6', 'Summary by Region', header_format)
    worksheet.write('C6', 'Total Revenue', header_format)
    worksheet.write('D6', 'Total Profit', header_format)
    
    for row, region in enumerate(regions, start=6):
        worksheet.write(row, 1, region)
        # SUMIFS Formula
        worksheet.write_formula(row, 2, f'=SUMIFS(\'Raw Data\'!D:D, \'Raw Data\'!B:B, "{region}")', currency_format)
        worksheet.write_formula(row, 3, f'=SUMIFS(\'Raw Data\'!F:F, \'Raw Data\'!B:B, "{region}")', currency_format)

    # Add a Bar Chart for Regional Revenue
    column_chart = workbook.add_chart({'type': 'column'})
    column_chart.add_series({
        'name': 'Total Revenue',
        'categories': ['Dashboard', 6, 1, 9, 1],
        'values':     ['Dashboard', 6, 2, 9, 2],
        'fill':       {'color': '#4facfe'},
    })
    column_chart.set_title({'name': 'Revenue by Region'})
    column_chart.set_y_axis({'name': 'Revenue ($)'})
    column_chart.set_legend({'position': 'none'})
    worksheet.insert_chart('B12', column_chart, {'x_scale': 1.2, 'y_scale': 1.2})

    # Add a Pie Chart for Profit Distribution
    pie_chart = workbook.add_chart({'type': 'pie'})
    pie_chart.add_series({
        'name': 'Profit Distribution',
        'categories': ['Dashboard', 6, 1, 9, 1],
        'values':     ['Dashboard', 6, 3, 9, 3],
        'points': [
            {'fill': {'color': '#1f497d'}},
            {'fill': {'color': '#4facfe'}},
            {'fill': {'color': '#43e97b'}},
            {'fill': {'color': '#ffb199'}},
        ]
    })
    pie_chart.set_title({'name': 'Profit Distribution'})
    worksheet.insert_chart('H12', pie_chart, {'x_scale': 1.2, 'y_scale': 1.2})

    # Set column widths
    worksheet.set_column('B:E', 20)
    data_sheet.set_column('A:F', 15)

    workbook.close()
    print("Dashboard 'Financial_Dashboard.xlsx' created successfully!")

if __name__ == '__main__':
    create_financial_dashboard()
