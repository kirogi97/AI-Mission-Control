from openpyxl.styles import Font, PatternFill, Border, Side, Alignment, Protection
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.hyperlink import Hyperlink

BG = '0F172A'
SURFACE = '111827'
SURFACE_ALT = '1E293B'
ACCENT = '3B82F6'
ACCENT_2 = '8B5CF6'
SUCCESS = '22C55E'
WARNING = 'F59E0B'
DANGER = 'EF4444'
TEXT = 'F8FAFC'
MUTED = 'CBD5E1'
BORDER = '334155'


def apply_brand_theme(ws, title, subtitle, max_rows=120, max_cols=30, freeze='A6'):
    ws.sheet_view.showGridLines = False
    ws.protection.sheet = False

    fill_bg = PatternFill(fill_type='solid', fgColor=BG)
    fill_surface = PatternFill(fill_type='solid', fgColor=SURFACE)
    fill_alt = PatternFill(fill_type='solid', fgColor=SURFACE_ALT)
    fill_accent = PatternFill(fill_type='solid', fgColor=ACCENT)
    fill_success = PatternFill(fill_type='solid', fgColor=SUCCESS)

    for row in ws.iter_rows(min_row=1, max_row=max(max_rows, ws.max_row + 8), min_col=1, max_col=max(max_cols, ws.max_column + 4)):
        for cell in row:
            cell.fill = fill_bg
            cell.font = Font(color=TEXT, size=10)
            cell.alignment = Alignment(vertical='center', wrap_text=True)

    thin = Side(style='thin', color=BORDER)
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    for row in ws.iter_rows(min_row=1, max_row=max(max_rows, ws.max_row + 8), min_col=1, max_col=max(max_cols, ws.max_column + 4)):
        for cell in row:
            cell.border = border

    ws.merge_cells('A1:O1')
    ws['A1'] = title
    ws['A1'].fill = fill_surface
    ws['A1'].font = Font(size=19, bold=True, color=TEXT)
    ws['A1'].alignment = Alignment(horizontal='left', vertical='center')
    ws.merge_cells('A2:O2')
    ws['A2'] = subtitle
    ws['A2'].fill = fill_surface
    ws['A2'].font = Font(size=11, color=MUTED)
    ws['A2'].alignment = Alignment(horizontal='left', vertical='center')

    ws.row_dimensions[1].height = 24
    ws.row_dimensions[2].height = 18

    for col in range(1, 20):
        ws.column_dimensions[get_column_letter(col)].width = 14 if col < 15 else 18

    ws['A4'] = 'System Overview'
    ws['A4'].font = Font(size=12, bold=True, color=TEXT)
    ws['A4'].fill = fill_alt
    ws['A4'].alignment = Alignment(horizontal='left')

    ws.freeze_panes = freeze
    return {
        'bg': fill_bg,
        'surface': fill_surface,
        'surface_alt': fill_alt,
        'accent': fill_accent,
        'success': fill_success,
        'warning': PatternFill(fill_type='solid', fgColor=WARNING),
        'danger': PatternFill(fill_type='solid', fgColor=DANGER),
    }


def add_sheet_nav(ws, actions, start_row=3, start_col=14):
    ws.cell(row=start_row, column=start_col).value = 'Quick Nav'
    ws.cell(row=start_row, column=start_col).font = Font(bold=True, color=TEXT)
    ws.cell(row=start_row, column=start_col).fill = PatternFill(fill_type='solid', fgColor=ACCENT)
    for idx, (label, target) in enumerate(actions, start=1):
        cell = ws.cell(row=start_row + idx, column=start_col)
        cell.value = label
        cell.fill = PatternFill(fill_type='solid', fgColor=SURFACE_ALT)
        cell.font = Font(color=TEXT, bold=True)
        cell.alignment = Alignment(horizontal='center')
        cell.hyperlink = target


def add_quick_actions(ws, actions, start_row=3, start_col=16):
    ws.cell(row=start_row, column=start_col).value = 'Quick Actions'
    ws.cell(row=start_row, column=start_col).font = Font(bold=True, color=TEXT)
    ws.cell(row=start_row, column=start_col).fill = PatternFill(fill_type='solid', fgColor=ACCENT_2)
    for idx, (label, target) in enumerate(actions, start=1):
        cell = ws.cell(row=start_row + idx, column=start_col)
        cell.value = label
        cell.fill = PatternFill(fill_type='solid', fgColor=SURFACE_ALT)
        cell.font = Font(color=TEXT, bold=True)
        cell.alignment = Alignment(horizontal='center')
        cell.hyperlink = target


def style_header_row(ws, header_range):
    for row in ws[header_range]:
        for cell in row:
            cell.fill = PatternFill(fill_type='solid', fgColor=ACCENT)
            cell.font = Font(color=TEXT, bold=True)
            cell.alignment = Alignment(horizontal='center', vertical='center')


def protect_sheet(ws, editable_ranges=None, password='AIMC2026'):
    ws.protection.sheet = True
    ws.protection.password = password
    ws.protection.sort = True
    ws.protection.autoFilter = True
    ws.protection.formatCells = False

    for row in ws.iter_rows():
        for cell in row:
            cell.protection = Protection(locked=True)

    if editable_ranges:
        for rng in editable_ranges:
            for row in ws[rng]:
                for cell in row:
                    cell.protection = Protection(locked=False)


def set_row_height(ws, row, height):
    ws.row_dimensions[row].height = height
