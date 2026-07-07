from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.chart import BarChart, LineChart, PieChart, Reference
from workbook_theme import apply_brand_theme, add_sheet_nav, add_quick_actions, style_header_row, protect_sheet

WORKBOOK_PATH = '/home/kirogi/Documents/AI-Mission-Control/AI-Mission-Control-Dashboard.xlsx'


def style_sheet(ws):
    bg = '1E1E2F'
    card = '25273D'
    primary = '3B82F6'
    success = '22C55E'
    warning = 'F59E0B'
    danger = 'EF4444'
    accent = '8B5CF6'
    text = 'FFFFFF'

    fill_bg = PatternFill(fill_type='solid', fgColor=bg)
    fill_card = PatternFill(fill_type='solid', fgColor=card)
    fill_primary = PatternFill(fill_type='solid', fgColor=primary)
    fill_success = PatternFill(fill_type='solid', fgColor=success)
    fill_warning = PatternFill(fill_type='solid', fgColor=warning)
    fill_danger = PatternFill(fill_type='solid', fgColor=danger)
    fill_accent = PatternFill(fill_type='solid', fgColor=accent)

    for row in ws.iter_rows(min_row=1, max_row=80, min_col=1, max_col=24):
        for cell in row:
            cell.fill = fill_bg
            cell.font = Font(color=text, size=10)
            cell.alignment = Alignment(vertical='center', wrap_text=True)

    return {
        'bg': fill_bg,
        'card': fill_card,
        'primary': fill_primary,
        'success': fill_success,
        'warning': fill_warning,
        'danger': fill_danger,
        'accent': fill_accent,
    }


def add_card(ws, start_cell, title, value_formula, spark_formula, icon, color, row_height=6):
    col = start_cell[0]
    row = int(start_cell[1:])
    ws.merge_cells(f'{col}{row}:{col}'+str(row + 1))
    ws[f'{col}{row}'] = icon
    ws[f'{col}{row}'].font = Font(size=16)
    ws[f'{col}{row+2}'] = title
    ws[f'{col}{row+2}'].font = Font(bold=True, color='E2E8F0', size=11)
    ws[f'{col}{row+3}'] = value_formula
    ws[f'{col}{row+3}'].font = Font(bold=True, size=18, color='FFFFFF')
    ws[f'{col}{row+4}'] = spark_formula
    ws[f'{col}{row+4}'].font = Font(color='C7D2FE', size=9)
    for cell_ref in [f'{col}{row}', f'{col}{row+2}', f'{col}{row+3}', f'{col}{row+4}']:
        ws[cell_ref].fill = PatternFill(fill_type='solid', fgColor='25273D')
    ws[f'{col}{row}'].fill = PatternFill(fill_type='solid', fgColor=color)
    ws.row_dimensions[row].height = 22
    ws.row_dimensions[row+1].height = 16
    ws.row_dimensions[row+2].height = 16
    ws.row_dimensions[row+3].height = 18
    ws.row_dimensions[row+4].height = 16


def add_line_chart(ws, title, data_range, cat_range, anchor):
    chart = LineChart()
    chart.type = 'line'
    chart.style = 10
    chart.height = 7
    chart.width = 12
    chart.title = title
    chart.y_axis.title = 'Value'
    chart.x_axis.title = 'Month'
    data = Reference(ws, min_row=data_range[0], max_row=data_range[1], min_col=data_range[2], max_col=data_range[2])
    cats = Reference(ws, min_row=cat_range[0], max_row=cat_range[1], min_col=cat_range[2], max_col=cat_range[2])
    chart.add_data(data, titles_from_data=False)
    chart.set_categories(cats)
    ws.add_chart(chart, anchor)


def add_donut_chart(ws, title, data_range, cat_range, anchor):
    chart = PieChart()
    chart.type = 'doughnut'
    chart.style = 10
    chart.height = 7
    chart.width = 10
    chart.title = title
    data = Reference(ws, min_row=data_range[0], max_row=data_range[1], min_col=data_range[2], max_col=data_range[2])
    cats = Reference(ws, min_row=cat_range[0], max_row=cat_range[1], min_col=cat_range[2], max_col=cat_range[2])
    chart.add_data(data, titles_from_data=False)
    chart.set_categories(cats)
    ws.add_chart(chart, anchor)


def build_dashboard_workbook():
    wb = Workbook()
    ws = wb.active
    ws.title = 'Dashboard'
    ws.sheet_view.showGridLines = False

    apply_brand_theme(ws, 'AI Mission Control', 'Premium operating system for AI career growth', max_rows=80, max_cols=24, freeze='A31')
    style_sheet(ws)

    ws.column_dimensions['A'].width = 18
    ws.column_dimensions['B'].width = 18
    ws.column_dimensions['C'].width = 18
    ws.column_dimensions['D'].width = 18
    ws.column_dimensions['E'].width = 18
    ws.column_dimensions['F'].width = 18
    ws.column_dimensions['G'].width = 18
    ws.column_dimensions['H'].width = 18
    ws.column_dimensions['I'].width = 18
    ws.column_dimensions['J'].width = 18
    ws.column_dimensions['K'].width = 18
    ws.column_dimensions['L'].width = 18
    ws.column_dimensions['M'].width = 18
    ws.column_dimensions['N'].width = 18
    ws.column_dimensions['O'].width = 18
    ws.column_dimensions['P'].width = 18
    ws.column_dimensions['Q'].width = 18

    for row in range(1, 7):
        for col in range(1, 18):
            ws.cell(row=row, column=col).fill = PatternFill(fill_type='solid', fgColor='25273D')

    ws['A4'] = 'Welcome back — your AI career is compounding. Keep momentum high and use this dashboard as the control center.'
    ws['A4'].font = Font(size=10, color='E2E8F0')
    ws['A5'] = 'Focus: Prompt Engineering • Next review: 3 days'
    ws['A5'].font = Font(size=10, color='A5B4FC')
    ws['A6'] = '✨'
    ws['A6'].font = Font(size=18)
    ws['A6'].fill = PatternFill(fill_type='solid', fgColor='3B82F6')

    # KPI cards
    add_card(ws, 'B8', 'Mission Progress', '=ROUND(AVERAGE(B31:B36)/16*100,0)&"%"', '=SPARKLINE(B31:B36,{"charttype","line";"color","#3B82F6";"linewidth",2})', '🚀', '3B82F6')
    add_card(ws, 'E8', 'Current Streak', '=SUM(B31:B36)', '=SPARKLINE(C31:C36,{"charttype","line";"color","#22C55E";"linewidth",2})', '🔥', '22C55E')
    add_card(ws, 'H8', 'Applications Submitted', '=SUM(B31:B36)', '=SPARKLINE(B31:B36,{"charttype","line";"color","#F59E0B";"linewidth",2})', '📬', 'F59E0B')
    add_card(ws, 'K8', 'Assessments Completed', '=SUM(C31:C36)', '=SPARKLINE(C31:C36,{"charttype","line";"color","#8B5CF6";"linewidth",2})', '🧪', '8B5CF6')

    add_card(ws, 'B15', 'Interviews', '=SUM(D31:D36)', '=SPARKLINE(D31:D36,{"charttype","line";"color","#3B82F6";"linewidth",2})', '🎤', '3B82F6')
    add_card(ws, 'E15', 'Projects Won', '=SUM(E31:E36)', '=SPARKLINE(E31:E36,{"charttype","line";"color","#22C55E";"linewidth",2})', '🏆', '22C55E')
    add_card(ws, 'H15', 'Monthly Earnings', '=F36', '=SPARKLINE(F31:F36,{"charttype","line";"color","#F59E0B";"linewidth",2})', '💸', 'F59E0B')
    add_card(ws, 'K15', 'Lifetime Earnings', '=SUM(F31:F36)', '=SPARKLINE(F31:F36,{"charttype","line";"color","#8B5CF6";"linewidth",2})', '📈', '8B5CF6')

    add_card(ws, 'B22', 'Learning %', '=ROUND(AVERAGE(G31:G36)/20*100,0)&"%"', '=SPARKLINE(G31:G36,{"charttype","line";"color","#3B82F6";"linewidth",2})', '📚', '3B82F6')
    add_card(ws, 'E22', 'Platform Score', '=ROUND(AVERAGE(H31:H36),1)', '=SPARKLINE(H31:H36,{"charttype","line";"color","#22C55E";"linewidth",2})', '🧠', '22C55E')

    # Trend data table
    ws['A30'] = 'Month'
    ws['B30'] = 'Applications'
    ws['C30'] = 'Assessments'
    ws['D30'] = 'Interviews'
    ws['E30'] = 'Projects'
    ws['F30'] = 'Earnings'
    ws['G30'] = 'Learning Hours'
    ws['H30'] = 'Platform Score'
    for cell in ['A30:H30']:
        for c in ws[cell]:
            for single_cell in c:
                single_cell.fill = PatternFill(fill_type='solid', fgColor='3B82F6')
                single_cell.font = Font(color='FFFFFF', bold=True)

    months = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun']
    values = [
        [4, 2, 1, 1, 1200, 8, 8.2],
        [6, 3, 2, 1, 1800, 10, 8.5],
        [8, 4, 3, 2, 2400, 12, 8.8],
        [10, 5, 3, 2, 2800, 14, 9.0],
        [12, 6, 4, 3, 3200, 15, 9.1],
        [14, 7, 4, 3, 3600, 16, 9.4],
    ]
    for idx, month in enumerate(months, start=31):
        ws[f'A{idx}'] = month
        for col_num, value in enumerate(values[idx - 31], start=2):
            ws.cell(row=idx, column=col_num, value=value)

    ws['A39'] = 'Focus Mix'
    ws['A39'].font = Font(size=12, bold=True, color='E2E8F0')
    ws['A40'] = 'Applications'
    ws['B40'] = 40
    ws['A41'] = 'Learning'
    ws['B41'] = 25
    ws['A42'] = 'Community'
    ws['B42'] = 20
    ws['A43'] = 'Portfolio'
    ws['B43'] = 15

    add_donut_chart(ws, 'Career Focus Mix', (40, 43, 2), (40, 43, 1), 'B45')
    add_line_chart(ws, 'Monthly Earnings', (31, 36, 6), (31, 36, 1), 'H45')
    add_line_chart(ws, 'Learning Growth', (31, 36, 7), (31, 36, 1), 'N45')
    add_line_chart(ws, 'Applications Trend', (31, 36, 2), (31, 36, 1), 'B58')

    ws['A60'] = 'Formula Notes'
    ws['A61'] = 'KPI formulas live in the card values and pull from the monthly trend table.'
    ws['A62'] = 'Charts reference the same data table for automatic updates.'
    ws['A60'].font = Font(size=12, bold=True, color='E2E8F0')
    for row in range(61, 63):
        ws.cell(row=row, column=1).font = Font(color='C7D2FE')

    add_sheet_nav(ws, [('CRM', 'https://example.com'), ('Planner', 'https://example.com'), ('Library', 'https://example.com')], start_row=3, start_col=19)
    add_quick_actions(ws, [('Open CRM', 'https://example.com'), ('Review Tasks', 'https://example.com')], start_row=7, start_col=19)
    protect_sheet(ws, editable_ranges=['A31:H63'])
    wb.save(WORKBOOK_PATH)


if __name__ == '__main__':
    build_dashboard_workbook()
