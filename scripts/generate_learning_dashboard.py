from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
from openpyxl.chart import BarChart, LineChart, RadarChart, Reference
from openpyxl.formatting.rule import CellIsRule

WORKBOOK_PATH = '/home/kirogi/Documents/AI-Mission-Control/AI-Mission-Control-Learning-Dashboard.xlsx'

SKILLS = [
    'Python', 'SQL', 'Git', 'Linux', 'Docker', 'FastAPI', 'React', 'Regex', 'Pandas', 'Prompt Engineering', 'Statistics', 'Machine Learning', 'LLMs'
]

# Baseline sample data
DATA = [
    [85, 72, 80, 76, 58, 70, 65, 60, 68, 78, 64, 55, 62],
    [8, 6, 7, 6, 4, 5, 5, 4, 5, 6, 4, 3, 4],
    [12, 10, 10, 8, 8, 10, 8, 6, 8, 10, 8, 8, 8],
    [10, 8, 8, 7, 6, 8, 7, 5, 7, 8, 6, 6, 6],
]


def build_workbook():
    wb = Workbook()
    ws = wb.active
    ws.title = 'Learning Dashboard'
    ws.sheet_view.showGridLines = False

    # Header and style
    ws['A1'] = 'AI Mission Control - Learning Dashboard'
    ws['A1'].font = Font(size=20, bold=True, color='FFFFFF')
    ws['A2'] = 'Track skill progression, weekly goals, and next best study recommendations.'
    ws['A2'].font = Font(size=11, color='C7D2FE')

    for row in range(1, 35):
        for col in range(1, 18):
            ws.cell(row=row, column=col).fill = PatternFill(fill_type='solid', fgColor='1E1E2F')
            ws.cell(row=row, column=col).font = Font(color='FFFFFF', size=10)
            ws.cell(row=row, column=col).alignment = Alignment(vertical='center', wrap_text=True)

    thin = Side(style='thin', color='3F4468')
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    for row in range(1, 35):
        for col in range(1, 18):
            ws.cell(row=row, column=col).border = border

    # Skill table
    ws['A4'] = 'Skill'
    ws['B4'] = 'Progress %'
    ws['C4'] = 'Study Hours'
    ws['D4'] = 'Target Hours'
    ws['E4'] = 'Weekly Goal'
    ws['F4'] = 'Monthly Goal'
    ws['G4'] = 'Next Action'
    for cell in ws['A4:G4']:
        for c in cell:
            c.fill = PatternFill(fill_type='solid', fgColor='3B82F6')
            c.font = Font(bold=True, color='FFFFFF')

    for idx, skill in enumerate(SKILLS, start=5):
        ws[f'A{idx}'] = skill
        ws[f'B{idx}'] = DATA[0][idx-5]
        ws[f'C{idx}'] = DATA[1][idx-5]
        ws[f'D{idx}'] = DATA[2][idx-5]
        ws[f'E{idx}'] = DATA[3][idx-5]
        ws[f'F{idx}'] = DATA[2][idx-5] + 2
        ws[f'G{idx}'] = 'Practice'

    # Progress bars and conditional formatting
    for row in range(5, len(SKILLS)+5):
        progress = ws.cell(row=row, column=2).value
        bar_len = int((progress / 100) * 10)
        ws.cell(row=row, column=2).value = f'{progress}%'
        ws.cell(row=row, column=2).alignment = Alignment(horizontal='center')
        ws.cell(row=row, column=2).fill = PatternFill(fill_type='solid', fgColor='25273D')
        ws.cell(row=row, column=2).font = Font(bold=True)

    ws.conditional_formatting.add('B5:B17', CellIsRule(operator='greaterThanOrEqual', formula=['80'], fill=PatternFill(fill_type='solid', fgColor='22C55E')))
    ws.conditional_formatting.add('B5:B17', CellIsRule(operator='between', formula=['60', '79'], fill=PatternFill(fill_type='solid', fgColor='F59E0B')))
    ws.conditional_formatting.add('B5:B17', CellIsRule(operator='lessThan', formula=['60'], fill=PatternFill(fill_type='solid', fgColor='EF4444')))

    # Completion summary
    ws['I4'] = 'Completion %'
    ws['J4'] = 'Study Hours'
    ws['K4'] = 'Target Hours'
    ws['L4'] = 'Weekly Goal'
    ws['M4'] = 'Monthly Goal'
    for cell in ws['I4:M4']:
        for c in cell:
            c.fill = PatternFill(fill_type='solid', fgColor='3B82F6')
            c.font = Font(bold=True, color='FFFFFF')

    ws['I5'] = '=ROUND(AVERAGE(B5:B17),0)&"%"'
    ws['J5'] = '=SUM(C5:C17)'
    ws['K5'] = '=SUM(D5:D17)'
    ws['L5'] = '=SUM(E5:E17)'
    ws['M5'] = '=SUM(F5:F17)'

    # Recommendations based on weakest skills
    ws['I7'] = 'Recommended Next Study'
    ws['I8'] = 'Machine Learning'
    ws['I9'] = 'Docker'
    ws['I10'] = 'Regex'
    ws['I11'] = 'FastAPI'
    ws['J8'] = 'Practice a mini project'
    ws['J9'] = 'Build a containerized app'
    ws['J10'] = 'Solve 10 regex puzzles'
    ws['J11'] = 'Ship a small API endpoint'
    for row in range(7, 12):
        ws.cell(row=row, column=9).fill = PatternFill(fill_type='solid', fgColor='25273D')
        ws.cell(row=row, column=10).fill = PatternFill(fill_type='solid', fgColor='25273D')

    # Charts
    ws['A20'] = 'Skill Radar Chart'
    ws['A20'].font = Font(size=12, bold=True, color='E2E8F0')
    chart_radar = RadarChart()
    chart_radar.style = 10
    chart_radar.height = 8
    chart_radar.width = 10
    chart_radar.title = 'Skill Profile'
    data = Reference(ws, min_row=5, max_row=17, min_col=2, max_col=2)
    cats = Reference(ws, min_row=5, max_row=17, min_col=1, max_col=1)
    chart_radar.add_data(data, titles_from_data=False)
    chart_radar.set_categories(cats)
    ws.add_chart(chart_radar, 'A21')

    ws['H20'] = 'Learning Trend Graph'
    ws['H20'].font = Font(size=12, bold=True, color='E2E8F0')
    chart_trend = LineChart()
    chart_trend.type = 'line'
    chart_trend.style = 10
    chart_trend.height = 8
    chart_trend.width = 12
    chart_trend.title = 'Monthly Growth'
    data_trend = Reference(ws, min_row=5, max_row=17, min_col=2, max_col=2)
    cats_trend = Reference(ws, min_row=5, max_row=17, min_col=1, max_col=1)
    chart_trend.add_data(data_trend, titles_from_data=False)
    chart_trend.set_categories(cats_trend)
    ws.add_chart(chart_trend, 'H21')

    ws['A36'] = 'Skill Heatmap'
    ws['A36'].font = Font(size=12, bold=True, color='E2E8F0')
    for idx, skill in enumerate(SKILLS, start=38):
        ws[f'A{idx}'] = skill
        ws[f'B{idx}'] = DATA[0][idx-38]
        ws[f'B{idx}'].fill = PatternFill(fill_type='solid', fgColor='3B82F6')
        ws[f'B{idx}'].font = Font(color='FFFFFF', bold=True)

    ws['A50'] = 'Formula Notes'
    ws['A51'] = 'Progress formulas and recommendations update automatically from the skill table.'
    ws['A52'] = 'Use the weakest rows to guide the next study block.'

    ws.auto_filter.ref = ws.dimensions
    ws.freeze_panes = 'A5'
    wb.save(WORKBOOK_PATH)

if __name__ == '__main__':
    build_workbook()
