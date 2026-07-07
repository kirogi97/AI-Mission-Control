from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
from openpyxl.formatting.rule import CellIsRule
from openpyxl.worksheet.datavalidation import DataValidation

WORKBOOK_PATH = '/home/kirogi/Documents/AI-Mission-Control/AI-Mission-Control-Calendar-and-Mission-Planner.xlsx'


def build_workbook():
    wb = Workbook()
    ws = wb.active
    ws.title = 'Calendar & Mission Planner'
    ws.sheet_view.showGridLines = False

    ws['A1'] = 'AI Mission Control - Calendar & Mission Planner'
    ws['A1'].font = Font(size=20, bold=True, color='FFFFFF')
    ws['A2'] = 'Plan interviews, applications, learning, and your 30-day AI challenge from one place.'
    ws['A2'].font = Font(size=11, color='C7D2FE')

    for row in range(1, 80):
        for col in range(1, 18):
            ws.cell(row=row, column=col).fill = PatternFill(fill_type='solid', fgColor='1E1E2F')
            ws.cell(row=row, column=col).font = Font(color='FFFFFF', size=10)
            ws.cell(row=row, column=col).alignment = Alignment(vertical='center', wrap_text=True)

    thin = Side(style='thin', color='3F4468')
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    for row in range(1, 80):
        for col in range(1, 18):
            ws.cell(row=row, column=col).border = border

    # Monthly calendar layout
    ws['A4'] = 'Monthly Calendar'
    ws['A4'].font = Font(size=12, bold=True, color='E2E8F0')
    days = ['Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat', 'Sun']
    for idx, day in enumerate(days, start=1):
        ws.cell(row=5, column=idx).value = day
        ws.cell(row=5, column=idx).fill = PatternFill(fill_type='solid', fgColor='3B82F6')
        ws.cell(row=5, column=idx).font = Font(bold=True, color='FFFFFF')

    for row in range(6, 11):
        for col in range(1, 8):
            ws.cell(row=row, column=col).value = f'•'

    # Reminders tables
    ws['J4'] = 'Interview Reminders'
    ws['J4'].font = Font(size=12, bold=True, color='E2E8F0')
    ws['J5'] = 'Task'
    ws['K5'] = 'Due Date'
    ws['L5'] = 'Done'
    tasks = [
        ['OpenAI screening', '2026-07-10', 'FALSE'],
        ['Anthropic panel prep', '2026-07-12', 'FALSE'],
        ['Turing system design', '2026-07-14', 'FALSE'],
    ]
    for idx, task in enumerate(tasks, start=6):
        ws.cell(row=idx, column=10).value = task[0]
        ws.cell(row=idx, column=11).value = task[1]
        ws.cell(row=idx, column=12).value = task[2]

    ws['J13'] = 'Application Reminders'
    ws['J13'].font = Font(size=12, bold=True, color='E2E8F0')
    ws['J14'] = 'Task'
    ws['K14'] = 'Due Date'
    ws['L14'] = 'Done'
    apps = [
        ['Submit portfolio link', '2026-07-08', 'FALSE'],
        ['Tailor resume for Abridge', '2026-07-09', 'FALSE'],
    ]
    for idx, task in enumerate(apps, start=15):
        ws.cell(row=idx, column=10).value = task[0]
        ws.cell(row=idx, column=11).value = task[1]
        ws.cell(row=idx, column=12).value = task[2]

    ws['J22'] = 'Learning Reminders'
    ws['J22'].font = Font(size=12, bold=True, color='E2E8F0')
    ws['J23'] = 'Task'
    ws['K23'] = 'Due Date'
    ws['L23'] = 'Done'
    learning = [
        ['FastAPI practice', '2026-07-07', 'FALSE'],
        ['Docker lab', '2026-07-08', 'FALSE'],
        ['LLM prompt eval drill', '2026-07-09', 'FALSE'],
    ]
    for idx, task in enumerate(learning, start=24):
        ws.cell(row=idx, column=10).value = task[0]
        ws.cell(row=idx, column=11).value = task[1]
        ws.cell(row=idx, column=12).value = task[2]

    # 30-day AI challenge
    ws['A13'] = '30-Day AI Challenge'
    ws['A13'].font = Font(size=12, bold=True, color='E2E8F0')
    ws['A14'] = 'Day'
    ws['B14'] = 'Challenge'
    ws['C14'] = 'Done'
    challenge = [
        [1, 'Ship a small AI app', 'FALSE'],
        [2, 'Write one case study', 'FALSE'],
        [3, 'Practice one interview prompt', 'FALSE'],
        [4, 'Publish one useful note', 'FALSE'],
    ]
    for idx, item in enumerate(challenge, start=15):
        ws.cell(row=idx, column=1).value = item[0]
        ws.cell(row=idx, column=2).value = item[1]
        ws.cell(row=idx, column=3).value = item[2]

    # Daily checklist and weekly summary
    ws['A24'] = 'Daily Checklist'
    ws['A24'].font = Font(size=12, bold=True, color='E2E8F0')
    ws['A25'] = 'Task'
    ws['B25'] = 'Done'
    daily = [
        ['Review applications', 'FALSE'],
        ['Study one concept', 'FALSE'],
        ['Send one follow-up', 'FALSE'],
    ]
    for idx, item in enumerate(daily, start=26):
        ws.cell(row=idx, column=1).value = item[0]
        ws.cell(row=idx, column=2).value = item[1]

    ws['D24'] = 'Weekly Summary'
    ws['D24'].font = Font(size=12, bold=True, color='E2E8F0')
    ws['D25'] = 'Progress %'
    ws['E25'] = '=ROUND((COUNTIF(C15:C18,"TRUE") + COUNTIF(L6:L8,"TRUE") + COUNTIF(L15:L16,"TRUE") + COUNTIF(L24:L26,"TRUE") + COUNTIF(C26:C28,"TRUE")) / 15 * 100, 0)&"%"'
    ws['D26'] = 'Remaining Days'
    ws['E26'] = '30 - 4'
    ws['D27'] = 'Current Streak'
    ws['E27'] = '4 days'

    # Add checkboxes and validation
    for col in ['C', 'L', 'B']:
        for row in range(15, 19) if col == 'C' else range(6, 9) if col == 'L' and row < 9 else range(15, 17) if col == 'L' and row < 17 else range(24, 29) if col == 'B' else []:
            pass

    # simpler explicit checkbox ranges
    for row in range(6, 9):
        ws.cell(row=row, column=12).value = False
    for row in range(15, 17):
        ws.cell(row=row, column=12).value = False
    for row in range(24, 27):
        ws.cell(row=row, column=12).value = False
    for row in range(15, 19):
        ws.cell(row=row, column=3).value = False
    for row in range(26, 29):
        ws.cell(row=row, column=2).value = False

    bool_dv = DataValidation(type='list', formula1='"TRUE,FALSE"', allow_blank=False)
    ws.add_data_validation(bool_dv)
    bool_dv.add('C15:C18')
    bool_dv.add('L6:L8')
    bool_dv.add('L15:L16')
    bool_dv.add('L24:L26')
    bool_dv.add('B26:B28')

    # conditional formatting for overdue tasks
    ws.conditional_formatting.add('K6:K8', CellIsRule(operator='lessThan', formula=['TODAY()'], fill=PatternFill(fill_type='solid', fgColor='EF4444')))
    ws.conditional_formatting.add('K15:K16', CellIsRule(operator='lessThan', formula=['TODAY()'], fill=PatternFill(fill_type='solid', fgColor='EF4444')))
    ws.conditional_formatting.add('K24:K26', CellIsRule(operator='lessThan', formula=['TODAY()'], fill=PatternFill(fill_type='solid', fgColor='EF4444')))

    # header fill
    for cell in ws['A4:A4']:
        pass
    for row in ws['A4:B4']:
        for c in row:
            c.fill = PatternFill(fill_type='solid', fgColor='3B82F6')
            c.font = Font(bold=True, color='FFFFFF')

    for row in ws['A14:C18']:
        for cell in row:
            cell.fill = PatternFill(fill_type='solid', fgColor='25273D')
    for row in ws['J5:L26']:
        for cell in row:
            cell.fill = PatternFill(fill_type='solid', fgColor='25273D')
    for row in ws['D24:E27']:
        for cell in row:
            cell.fill = PatternFill(fill_type='solid', fgColor='25273D')

    ws.auto_filter.ref = ws.dimensions
    ws.freeze_panes = 'A5'
    wb.save(WORKBOOK_PATH)

if __name__ == '__main__':
    build_workbook()
