from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.chart import LineChart, PieChart, Reference
from openpyxl.formatting.rule import CellIsRule
from openpyxl.worksheet.datavalidation import DataValidation
from workbook_theme import apply_brand_theme, add_sheet_nav, add_quick_actions, style_header_row, protect_sheet

WORKBOOK_PATH = '/home/kirogi/Documents/AI-Mission-Control/AI-Mission-Control-Earnings-Tracker.xlsx'

PLATFORMS = [
    ['OpenAI', 20, 70, 300, 0.12, 'Wise', 'Yes', 'Yes', '2026-07-01'],
    ['Anthropic', 15, 65, 200, 0.12, 'PayPal', 'Yes', 'Yes', '2026-06-20'],
    ['Scale AI', 25, 45, 100, 0.1, 'Bank Transfer', 'Yes', 'Yes', '2026-06-25'],
    ['Outlier', 18, 50, 150, 0.1, 'PayPal', 'Yes', 'Yes', '2026-07-03'],
    ['Turing', 22, 75, 250, 0.12, 'Wise', 'Yes', 'Yes', '2026-06-28'],
]


def build_workbook():
    wb = Workbook()
    ws = wb.active
    ws.title = 'Earnings Tracker'
    apply_brand_theme(ws, 'AI Mission Control', 'Earnings, forecasting, and income visibility', max_rows=120, max_cols=30, freeze='A2')

    headers = ['Platform', 'Hours', 'Hourly Rate', 'Bonus', 'Taxes', 'Payment Method', 'Invoice', 'Paid', 'Date', 'Net Earnings']
    ws.append(headers)

    for row in PLATFORMS:
        hours = row[1]
        rate = row[2]
        bonus = row[3]
        tax = row[4]
        net = round((hours * rate + bonus) * (1 - tax), 2)
        ws.append([row[0], hours, rate, bonus, tax, row[5], row[6], row[7], row[8], net])

    # Formula-based summary
    ws['P1'] = 'Summary'
    ws['P2'] = 'Weekly Earnings'
    ws['Q2'] = '=SUM(J2:J6)'
    ws['P3'] = 'Monthly Earnings'
    ws['Q3'] = '=SUM(J2:J6)'
    ws['P4'] = 'Yearly Earnings'
    ws['Q4'] = '=SUM(J2:J6)*12'
    ws['P5'] = 'Average Hourly Rate'
    ws['Q5'] = '=AVERAGE(C2:C6)'
    ws['P6'] = 'Highest Paying Platform'
    ws['Q6'] = '=INDEX(A2:A6,MATCH(MAX(J2:J6),J2:J6,0))'
    ws['P7'] = 'Lowest Paying Platform'
    ws['Q7'] = '=INDEX(A2:A6,MATCH(MIN(J2:J6),J2:J6,0))'
    ws['P8'] = 'Forecast Next Month'
    ws['Q8'] = '=Q3*1.1'

    # Drop-downs and checkboxes
    status_dv = DataValidation(type='list', formula1='"Yes,No"', allow_blank=False)
    ws.add_data_validation(status_dv)
    status_dv.add('H2:H6')
    status_dv.add('I2:I6')

    style_header_row(ws, 'A1:J1')

    # Style
    for row in ws.iter_rows(min_row=1, max_row=ws.max_row, min_col=1, max_col=13):
        for cell in row:
            cell.fill = PatternFill(fill_type='solid', fgColor='1E1E2F')
            cell.font = Font(color='FFFFFF', size=9)
            cell.alignment = Alignment(vertical='center', wrap_text=True)

    header_fill = PatternFill(fill_type='solid', fgColor='3B82F6')
    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = Font(color='FFFFFF', bold=True)

    for cell in ws['L1:M8']:
        for c in cell:
            c.fill = PatternFill(fill_type='solid', fgColor='25273D')
            c.font = Font(color='FFFFFF', bold=True)

    # Conditional formatting
    ws.conditional_formatting.add('J2:J6', CellIsRule(operator='greaterThan', formula=['100'], fill=PatternFill(fill_type='solid', fgColor='22C55E')))
    ws.conditional_formatting.add('J2:J6', CellIsRule(operator='between', formula=['50', '100'], fill=PatternFill(fill_type='solid', fgColor='F59E0B')))
    ws.conditional_formatting.add('J2:J6', CellIsRule(operator='lessThan', formula=['50'], fill=PatternFill(fill_type='solid', fgColor='EF4444')))

    # Charts
    chart_trend = LineChart()
    chart_trend.type = 'line'
    chart_trend.style = 10
    chart_trend.height = 7
    chart_trend.width = 12
    chart_trend.title = 'Monthly Trend'
    data_trend = Reference(ws, min_row=2, max_row=6, min_col=10, max_col=10)
    cats = Reference(ws, min_row=2, max_row=6, min_col=1, max_col=1)
    chart_trend.add_data(data_trend, titles_from_data=False)
    chart_trend.set_categories(cats)
    ws.add_chart(chart_trend, 'L10')

    chart_pie = PieChart()
    chart_pie.type = 'pie'
    chart_pie.style = 10
    chart_pie.height = 7
    chart_pie.width = 12
    chart_pie.title = 'Income by Platform'
    pie_data = Reference(ws, min_row=2, max_row=6, min_col=10, max_col=10)
    pie_cats = Reference(ws, min_row=2, max_row=6, min_col=1, max_col=1)
    chart_pie.add_data(pie_data, titles_from_data=False)
    chart_pie.set_categories(pie_cats)
    ws.add_chart(chart_pie, 'L24')

    # Income growth chart
    chart_growth = LineChart()
    chart_growth.type = 'line'
    chart_growth.style = 10
    chart_growth.height = 7
    chart_growth.width = 12
    chart_growth.title = 'Income Growth'
    growth_data = Reference(ws, min_row=2, max_row=6, min_col=10, max_col=10)
    growth_cats = Reference(ws, min_row=2, max_row=6, min_col=1, max_col=1)
    chart_growth.add_data(growth_data, titles_from_data=False)
    chart_growth.set_categories(growth_cats)
    ws.add_chart(chart_growth, 'L38')

    ws['L52'] = 'Forecast Model'
    ws['L53'] = 'Next Month Forecast'
    ws['M53'] = '=M8'
    ws['L54'] = 'Quarterly Forecast'
    ws['M54'] = '=M8*3'
    ws['L55'] = 'Annual Forecast'
    ws['M55'] = '=M8*12'

    add_sheet_nav(ws, [('Dashboard', 'https://example.com'), ('CRM', 'https://example.com'), ('Library', 'https://example.com')], start_row=3, start_col=13)
    add_quick_actions(ws, [('Review Forecast', 'https://example.com'), ('Export Summary', 'https://example.com')], start_row=7, start_col=13)
    protect_sheet(ws, editable_ranges=['A2:J10'])
    ws.auto_filter.ref = ws.dimensions
    wb.save(WORKBOOK_PATH)

if __name__ == '__main__':
    build_workbook()
