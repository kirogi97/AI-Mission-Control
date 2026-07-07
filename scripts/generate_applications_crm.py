from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.formatting.rule import CellIsRule
from openpyxl.worksheet.datavalidation import DataValidation
from workbook_theme import apply_brand_theme, add_sheet_nav, add_quick_actions, style_header_row, protect_sheet

WORKBOOK_PATH = '/home/kirogi/Documents/AI-Mission-Control/AI-Mission-Control-Applications-CRM.xlsx'

HEADERS = [
    'Platform', 'Website', 'Role', 'Resume Version', 'Cover Letter', 'Applied', 'Assessment', 'Interview', 'Offer', 'Rejected', 'Status', 'Priority', 'Next Follow-up', 'Feedback', 'Recruiter', 'Salary', 'Notes'
]

STATUSES = ['Planned', 'Applied', 'Assessment', 'Interview', 'Offer', 'Rejected']
PRIORITIES = ['Low', 'Medium', 'High']

SAMPLE_ROWS = [
    ['OpenAI', 'https://openai.com', 'AI Engineer', 'v2', 'Yes', 'FALSE', 'FALSE', 'FALSE', 'FALSE', 'FALSE', 'Planned', 'High', '2026-07-10', 'Need stronger systems design story', 'TBD', 'TBD', 'Apply with Python and FastAPI case study'],
    ['Anthropic', 'https://www.anthropic.com', 'Applied ML Engineer', 'v2', 'Yes', 'TRUE', 'FALSE', 'FALSE', 'FALSE', 'FALSE', 'Applied', 'High', '2026-07-12', 'Pending recruiter response', 'TBD', 'TBD', 'Follow up in 3 days'],
    ['Scale AI', 'https://scale.com', 'Data Evaluator', 'v1', 'No', 'TRUE', 'TRUE', 'FALSE', 'FALSE', 'FALSE', 'Assessment', 'Medium', '2026-07-11', 'Assessment due soon', 'TBD', 'TBD', 'Great for quick evaluation work'],
    ['Turing', 'https://turing.com', 'Senior Python Engineer', 'v3', 'Yes', 'TRUE', 'TRUE', 'TRUE', 'FALSE', 'FALSE', 'Interview', 'High', '2026-07-14', 'Prepare behavioral stories', 'TBD', 'TBD', 'Strong fit for engineering transition'],
    ['Outlier', 'https://outlier.ai', 'AI Coding Evaluator', 'v2', 'Yes', 'TRUE', 'TRUE', 'FALSE', 'FALSE', 'FALSE', 'Assessment', 'Medium', '2026-07-13', 'Need to complete coding challenge', 'TBD', 'TBD', 'Good active pipeline'],
    ['Abridge', 'https://www.abridge.com', 'Healthcare AI Engineer', 'v3', 'Yes', 'TRUE', 'FALSE', 'FALSE', 'FALSE', 'FALSE', 'Applied', 'High', '2026-07-15', 'Tailor healthcare case study', 'TBD', 'TBD', 'Great target role'],
]


def build_workbook():
    wb = Workbook()
    ws = wb.active
    ws.title = 'Application CRM'
    apply_brand_theme(ws, 'AI Mission Control', 'Application CRM and follow-up hub', max_rows=120, max_cols=30, freeze='A2')

    ws.append(HEADERS)
    for row in SAMPLE_ROWS:
        ws.append(row)

    # Add dropdowns for status and priority
    status_dv = DataValidation(type='list', formula1=f'"{",".join(STATUSES)}"', allow_blank=False)
    priority_dv = DataValidation(type='list', formula1=f'"{",".join(PRIORITIES)}"', allow_blank=False)
    ws.add_data_validation(status_dv)
    ws.add_data_validation(priority_dv)
    status_dv.add(f'K2:K{ws.max_row}')
    priority_dv.add(f'L2:L{ws.max_row}')

    # Add checkboxes for booleans
    for col in ['G', 'H', 'I', 'J', 'F']:
        for row in range(2, ws.max_row + 1):
            cell = ws.cell(row=row, column=ord(col) - 64)
            if cell.coordinate in ws.merged_cells:
                continue
            if cell.value in (True, False):
                continue
            cell.value = False
            cell.alignment = Alignment(horizontal='center')

    # Add validation for checkboxes
    bool_dv = DataValidation(type='list', formula1='"TRUE,FALSE"', allow_blank=False)
    ws.add_data_validation(bool_dv)
    bool_dv.add(f'F2:F{ws.max_row}')
    bool_dv.add(f'G2:G{ws.max_row}')
    bool_dv.add(f'H2:H{ws.max_row}')
    bool_dv.add(f'I2:I{ws.max_row}')
    bool_dv.add(f'J2:J{ws.max_row}')

    style_header_row(ws, 'A1:Q1')

    # Style sheet
    for row in ws.iter_rows(min_row=1, max_row=ws.max_row, min_col=1, max_col=17):
        for cell in row:
            cell.fill = PatternFill(fill_type='solid', fgColor='1E1E2F')
            cell.font = Font(color='FFFFFF', size=9)
            cell.alignment = Alignment(vertical='center', wrap_text=True)

    header_fill = PatternFill(fill_type='solid', fgColor='3B82F6')
    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = Font(color='FFFFFF', bold=True)

    # Conditional formatting for status colors
    colors = {
        'Planned': '7C3AED',
        'Applied': '3B82F6',
        'Assessment': 'F59E0B',
        'Interview': '22C55E',
        'Offer': '22C55E',
        'Rejected': 'EF4444',
    }
    for status, color in colors.items():
        ws.conditional_formatting.add('K2:K100', CellIsRule(operator='equal', formula=[f'"{status}"'], fill=PatternFill(fill_type='solid', fgColor=color)))

    # Priority formatting
    ws.conditional_formatting.add('L2:L100', CellIsRule(operator='equal', formula=['"High"'], fill=PatternFill(fill_type='solid', fgColor='EF4444')))
    ws.conditional_formatting.add('L2:L100', CellIsRule(operator='equal', formula=['"Medium"'], fill=PatternFill(fill_type='solid', fgColor='F59E0B')))
    ws.conditional_formatting.add('L2:L100', CellIsRule(operator='equal', formula=['"Low"'], fill=PatternFill(fill_type='solid', fgColor='22C55E')))

    # Automatic reminders (formula-based)
    ws['Q1'] = 'Reminder'
    ws['Q2'] = '=IF(AND(K2="Applied", M2<>""), "Follow up by "&TEXT(M2,"yyyy-mm-dd"), "")'
    ws['Q3'] = '=IF(AND(K3="Assessment", M3<>""), "Follow up by "&TEXT(M3,"yyyy-mm-dd"), "")'
    ws['Q4'] = '=IF(AND(K4="Interview", M4<>""), "Follow up by "&TEXT(M4,"yyyy-mm-dd"), "")'
    ws['Q5'] = '=IF(AND(K5="Offer", M5<>""), "Follow up by "&TEXT(M5,"yyyy-mm-dd"), "")'
    ws['Q6'] = '=IF(AND(K6="Rejected", M6<>""), "Follow up by "&TEXT(M6,"yyyy-mm-dd"), "")'

    # Statistics summary
    ws['R1'] = 'Application Statistics'
    ws['R2'] = 'Total Applications'
    ws['S2'] = f'=COUNTA(A2:A{ws.max_row})'
    ws['R3'] = 'Applied'
    ws['S3'] = '=COUNTIF(K2:K100,"Applied")'
    ws['R4'] = 'Assessments'
    ws['S4'] = '=COUNTIF(K2:K100,"Assessment")'
    ws['R5'] = 'Interviews'
    ws['S5'] = '=COUNTIF(K2:K100,"Interview")'
    ws['R6'] = 'Offers'
    ws['S6'] = '=COUNTIF(K2:K100,"Offer")'
    ws['R7'] = 'Rejected'
    ws['S7'] = '=COUNTIF(K2:K100,"Rejected")'
    ws['R8'] = 'Next Follow-up Count'
    ws['S8'] = '=COUNTIF(M2:M100,">"&TODAY()-1)'

    for row in ws['R2:S8']:
        for cell in row:
            cell.fill = PatternFill(fill_type='solid', fgColor='25273D')
            cell.font = Font(color='FFFFFF', size=10)

    ws['R2'].font = Font(bold=True)

    # Filters and freeze panes
    add_sheet_nav(ws, [('Dashboard', 'https://example.com'), ('Planner', 'https://example.com'), ('Library', 'https://example.com')], start_row=3, start_col=19)
    add_quick_actions(ws, [('Add Application', 'https://example.com'), ('Review Follow-ups', 'https://example.com')], start_row=7, start_col=19)
    protect_sheet(ws, editable_ranges=['A2:Q100'])
    ws.auto_filter.ref = ws.dimensions

    wb.save(WORKBOOK_PATH)

if __name__ == '__main__':
    build_workbook()
