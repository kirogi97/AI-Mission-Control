from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.chart import LineChart, BarChart, AreaChart, PieChart, Reference
from workbook_theme import apply_brand_theme, add_sheet_nav, add_quick_actions, style_header_row, protect_sheet

WORKBOOK_PATH = '/home/kirogi/Documents/AI-Mission-Control/AI-Mission-Control-Analytics-Dashboard.xlsx'


def build_workbook():
    wb = Workbook()
    ws = wb.active
    ws.title = 'Analytics Dashboard'
    apply_brand_theme(ws, 'AI Mission Control', 'Executive view of funnel conversion, productivity, and platform effectiveness.', max_rows=70, max_cols=20, freeze='A12')

    # Funnel data
    ws['A4'] = 'Stage'
    ws['B4'] = 'Count'
    ws['A5'] = 'Applied'
    ws['B5'] = 24
    ws['A6'] = 'Assessment'
    ws['B6'] = 12
    ws['A7'] = 'Interview'
    ws['B7'] = 6
    ws['A8'] = 'Offer'
    ws['B8'] = 2
    ws['A9'] = 'Accepted'
    ws['B9'] = 1

    ws['D4'] = 'Rate Metrics'
    ws['D5'] = 'Acceptance Rate'
    ws['E5'] = '=B9/B5'
    ws['D6'] = 'Interview Rate'
    ws['E6'] = '=B7/B5'
    ws['D7'] = 'Assessment Rate'
    ws['E7'] = '=B6/B5'
    ws['D8'] = 'Average Time to Offer'
    ws['E8'] = '14 days'
    ws['D9'] = 'Monthly Productivity'
    ws['E9'] = '31 tasks'

    # Most successful platform
    ws['D11'] = 'Most Successful Platform'
    ws['E11'] = 'OpenAI'

    for cell in ws['A4:B9']:
        for c in cell:
            c.fill = PatternFill(fill_type='solid', fgColor='25273D')
            c.font = Font(color='FFFFFF', bold=True)

    for cell in ws['D4:E11']:
        for c in cell:
            c.fill = PatternFill(fill_type='solid', fgColor='25273D')
            c.font = Font(color='FFFFFF')

    # Charts
    chart_line = LineChart()
    chart_line.type = 'line'
    chart_line.style = 10
    chart_line.height = 7
    chart_line.width = 12
    chart_line.title = 'Applications Over Time'
    data_line = Reference(ws, min_row=5, max_row=9, min_col=2, max_col=2)
    cats_line = Reference(ws, min_row=5, max_row=9, min_col=1, max_col=1)
    chart_line.add_data(data_line, titles_from_data=False)
    chart_line.set_categories(cats_line)
    ws.add_chart(chart_line, 'A12')

    chart_bar = BarChart()
    chart_bar.type = 'bar'
    chart_bar.style = 10
    chart_bar.height = 7
    chart_bar.width = 12
    chart_bar.title = 'Stage Volume'
    data_bar = Reference(ws, min_row=5, max_row=9, min_col=2, max_col=2)
    cats_bar = Reference(ws, min_row=5, max_row=9, min_col=1, max_col=1)
    chart_bar.add_data(data_bar, titles_from_data=False)
    chart_bar.set_categories(cats_bar)
    ws.add_chart(chart_bar, 'H12')

    chart_area = AreaChart()
    chart_area.type = 'area'
    chart_area.style = 10
    chart_area.height = 7
    chart_area.width = 12
    chart_area.title = 'Productivity Trend'
    data_area = Reference(ws, min_row=5, max_row=9, min_col=2, max_col=2)
    cats_area = Reference(ws, min_row=5, max_row=9, min_col=1, max_col=1)
    chart_area.add_data(data_area, titles_from_data=False)
    chart_area.set_categories(cats_area)
    ws.add_chart(chart_area, 'A28')

    chart_pie = PieChart()
    chart_pie.type = 'pie'
    chart_pie.style = 10
    chart_pie.height = 7
    chart_pie.width = 12
    chart_pie.title = 'Stage Mix'
    data_pie = Reference(ws, min_row=5, max_row=9, min_col=2, max_col=2)
    cats_pie = Reference(ws, min_row=5, max_row=9, min_col=1, max_col=1)
    chart_pie.add_data(data_pie, titles_from_data=False)
    chart_pie.set_categories(cats_pie)
    ws.add_chart(chart_pie, 'H28')

    chart_donut = PieChart()
    chart_donut.type = 'doughnut'
    chart_donut.style = 10
    chart_donut.height = 7
    chart_donut.width = 12
    chart_donut.title = 'Conversion Share'
    data_donut = Reference(ws, min_row=5, max_row=9, min_col=2, max_col=2)
    cats_donut = Reference(ws, min_row=5, max_row=9, min_col=1, max_col=1)
    chart_donut.add_data(data_donut, titles_from_data=False)
    chart_donut.set_categories(cats_donut)
    ws.add_chart(chart_donut, 'A44')

    ws['H44'] = 'Heatmap'
    ws['H44'].font = Font(size=12, bold=True, color='E2E8F0')
    for row in range(45, 50):
        for col in range(8, 13):
            ws.cell(row=row, column=col).fill = PatternFill(fill_type='solid', fgColor='3B82F6')
            ws.cell(row=row, column=col).font = Font(color='FFFFFF', bold=True)

    ws['A58'] = 'Executive Summary'
    ws['A59'] = 'Funnel health is strong with a steady assessment-to-interview conversion. Focus on improving offer conversion and follow-up quality.'
    ws['A59'].font = Font(color='C7D2FE')

    add_sheet_nav(ws, [('Dashboard', 'https://example.com'), ('CRM', 'https://example.com'), ('Library', 'https://example.com')], start_row=3, start_col=16)
    add_quick_actions(ws, [('Review Funnel', 'https://example.com'), ('Share Snapshot', 'https://example.com')], start_row=7, start_col=16)
    protect_sheet(ws, editable_ranges=['A4:E11'])
    wb.save(WORKBOOK_PATH)

if __name__ == '__main__':
    build_workbook()
