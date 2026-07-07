from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
from openpyxl.chart import BarChart, Reference

WORKBOOK_PATH = '/home/kirogi/Documents/AI-Mission-Control/AI-Mission-Control-Gamification-Dashboard.xlsx'

ACHIEVEMENTS = [
    ('First Application', '🎯', 'B5', 1),
    ('5 Applications', '📝', 'B5', 5),
    ('10 Applications', '📬', 'B5', 10),
    ('25 Applications', '🚀', 'B5', 25),
    ('50 Applications', '🏆', 'B5', 50),
    ('First Interview', '🎤', 'B6', 1),
    ('First Job', '💼', 'B10', 1),
    ('First $100', '💵', 'B7', 100),
    ('First $500', '💸', 'B7', 500),
    ('First $1000', '💎', 'B7', 1000),
    ('100 Hours Learning', '📚', 'B8', 100),
    ('30 Day Streak', '🔥', 'B9', 30),
]


def build_progress_bar(percent: float) -> str:
    filled = int(round(percent * 10))
    filled = max(0, min(10, filled))
    return '█' * filled + '░' * (10 - filled)


def build_workbook():
    wb = Workbook()
    ws = wb.active
    ws.title = 'Gamification Dashboard'
    ws.sheet_view.showGridLines = False

    ws['A1'] = 'AI Mission Control - Gamification Dashboard'
    ws['A1'].font = Font(size=20, bold=True, color='FFFFFF')
    ws['A2'] = 'Unlock achievements automatically as your career momentum grows.'
    ws['A2'].font = Font(size=11, color='C7D2FE')

    for row in range(1, 80):
        for col in range(1, 20):
            ws.cell(row=row, column=col).fill = PatternFill(fill_type='solid', fgColor='1E1E2F')
            ws.cell(row=row, column=col).font = Font(color='FFFFFF', size=10)
            ws.cell(row=row, column=col).alignment = Alignment(vertical='center', wrap_text=True)

    thin = Side(style='thin', color='3F4468')
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    for row in range(1, 80):
        for col in range(1, 20):
            ws.cell(row=row, column=col).border = border

    # Metrics
    ws['A4'] = 'Current Stats'
    ws['A4'].font = Font(size=12, bold=True, color='E2E8F0')
    ws['A5'] = 'Applications'
    ws['B5'] = 6
    ws['A6'] = 'Interviews'
    ws['B6'] = 1
    ws['A7'] = 'Earnings'
    ws['B7'] = 650
    ws['A8'] = 'Learning Hours'
    ws['B8'] = 42
    ws['A9'] = 'Streak Days'
    ws['B9'] = 4
    ws['A10'] = 'Jobs'
    ws['B10'] = 0

    # Achievement table
    ws['D4'] = 'Achievement'
    ws['E4'] = 'Icon'
    ws['F4'] = 'Progress'
    ws['G4'] = 'Target'
    ws['H4'] = 'Status'
    ws['I4'] = 'Bar'
    for cell in ws['D4:I4']:
        for c in cell:
            c.fill = PatternFill(fill_type='solid', fgColor='3B82F6')
            c.font = Font(color='FFFFFF', bold=True)

    for idx, (name, icon, metric_cell, target) in enumerate(ACHIEVEMENTS, start=5):
        ws.cell(row=idx, column=4).value = name
        ws.cell(row=idx, column=5).value = icon
        ws.cell(row=idx, column=6).value = f'=MIN({metric_cell}/{target},1)'
        ws.cell(row=idx, column=7).value = target
        ws.cell(row=idx, column=8).value = f'=IF({metric_cell}>={target},"Unlocked","Locked")'
        current_value = ws[metric_cell].value or 0
        percent = min(current_value / target, 1) if target else 0
        ws.cell(row=idx, column=9).value = build_progress_bar(percent)
        ws.cell(row=idx, column=9).font = Font(name='Consolas', color='22C55E' if current_value >= target else 'F59E0B')

    # Badge cards
    ws['K4'] = 'Badge Cards'
    ws['K4'].font = Font(size=12, bold=True, color='E2E8F0')
    for idx, (name, icon, metric_cell, target) in enumerate(ACHIEVEMENTS, start=5):
        current_value = ws[metric_cell].value or 0
        status = 'Unlocked' if current_value >= target else 'Locked'
        ws.cell(row=idx, column=11).value = icon
        ws.cell(row=idx, column=12).value = name
        ws.cell(row=idx, column=13).value = status
        ws.cell(row=idx, column=13).fill = PatternFill(fill_type='solid', fgColor='22C55E' if status == 'Unlocked' else 'EF4444')
        ws.cell(row=idx, column=14).value = build_progress_bar(min(current_value / target, 1) if target else 0)

    # Summary
    ws['K14'] = 'Unlocked'
    ws['L14'] = '=COUNTIF(H5:H16,"Unlocked")'
    ws['K15'] = 'Locked'
    ws['L15'] = '=COUNTIF(H5:H16,"Locked")'
    ws['K16'] = 'Progress'
    ws['L16'] = '=ROUND(L14/12*100,0)&"%"'

    chart = BarChart()
    chart.type = 'bar'
    chart.style = 10
    chart.height = 7
    chart.width = 12
    chart.title = 'Achievement Progress'
    data = Reference(ws, min_row=5, max_row=16, min_col=6, max_col=6)
    cats = Reference(ws, min_row=5, max_row=16, min_col=4, max_col=4)
    chart.add_data(data, titles_from_data=False)
    chart.set_categories(cats)
    ws.add_chart(chart, 'A20')

    ws.auto_filter.ref = ws.dimensions
    ws.freeze_panes = 'A5'
    wb.save(WORKBOOK_PATH)

if __name__ == '__main__':
    build_workbook()
