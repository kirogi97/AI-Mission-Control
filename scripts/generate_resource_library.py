from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment

WORKBOOK_PATH = '/home/kirogi/Documents/AI-Mission-Control/AI-Mission-Control-Resource-Library.xlsx'

CATEGORIES = [
    'Python', 'SQL', 'Git', 'Linux', 'Regex', 'Prompt Engineering', 'FastAPI', 'React',
    'Machine Learning', 'AI', 'Resume Templates', 'Interview Questions', 'Discord Communities',
    'Reddit Communities', 'YouTube Channels', 'Free Certifications', 'Books', 'Podcasts'
]

RESOURCES = [
    ['Python Crash Course', 'https://www.python.org', 'Beginner', '10 hrs', 'Python', '4.8', 'python, beginner, fundamentals'],
    ['SQLBolt', 'https://sqlbolt.com', 'Beginner', '6 hrs', 'SQL', '4.7', 'sql, beginner, practice'],
    ['Learn Git Branching', 'https://learngitbranching.js.org', 'Beginner', '4 hrs', 'Git', '4.8', 'git, branching, visual'],
    ['Linux Journey', 'https://linuxjourney.com', 'Beginner', '12 hrs', 'Linux', '4.6', 'linux, terminal, basics'],
    ['Regex101', 'https://regex101.com', 'Intermediate', '3 hrs', 'Regex', '4.9', 'regex, testing, patterns'],
    ['Learn Prompting', 'https://learnprompting.org', 'Beginner', '8 hrs', 'Prompt Engineering', '4.8', 'prompting, llm, ai'],
    ['FastAPI Tutorial', 'https://fastapi.tiangolo.com', 'Intermediate', '6 hrs', 'FastAPI', '4.8', 'fastapi, api, python'],
    ['React Docs', 'https://react.dev', 'Beginner', '8 hrs', 'React', '4.9', 'react, ui, javascript'],
    ['Machine Learning Crash Course', 'https://developers.google.com/machine-learning/crash-course', 'Intermediate', '10 hrs', 'Machine Learning', '4.7', 'ml, tensorflow, basics'],
    ['OpenAI Cookbook', 'https://cookbook.openai.com', 'Intermediate', '7 hrs', 'AI', '4.8', 'ai, llm, examples'],
    ['Resume Template Pack', 'https://resumegenius.com', 'Beginner', '2 hrs', 'Resume Templates', '4.5', 'resume, templates, career'],
    ['Interviewing.io', 'https://interviewing.io', 'Intermediate', '5 hrs', 'Interview Questions', '4.7', 'interview, practice, mock'],
    ['AI Engineer Discord', 'https://discord.com', 'Beginner', '2 hrs', 'Discord Communities', '4.6', 'discord, ai, community'],
    ['r/learnprogramming', 'https://www.reddit.com/r/learnprogramming', 'Beginner', '3 hrs', 'Reddit Communities', '4.5', 'reddit, learning, community'],
    ['Traversy Media', 'https://www.youtube.com/@TraversyMedia', 'Beginner', '10 hrs', 'YouTube Channels', '4.8', 'youtube, web, tutorials'],
    ['Google Cloud Skills Boost', 'https://www.cloudskillsboost.google', 'Beginner', '20 hrs', 'Free Certifications', '4.6', 'certification, cloud, free'],
    ['Deep Learning Book', 'https://www.deeplearningbook.org', 'Advanced', '40 hrs', 'Books', '4.7', 'book, deep learning, theory'],
    ['Software Engineering Daily', 'https://softwareengineeringdaily.com', 'Beginner', '8 hrs', 'Podcasts', '4.6', 'podcast, engineering, interviews'],
]


def build_workbook():
    wb = Workbook()
    ws = wb.active
    ws.title = 'Resource Library'
    ws.sheet_view.showGridLines = False

    ws['A1'] = 'AI Mission Control - Resource Library'
    ws['A1'].font = Font(size=20, bold=True, color='FFFFFF')
    ws['A2'] = 'Search, sort, and discover the best tools for your learning path.'
    ws['A2'].font = Font(size=11, color='C7D2FE')

    for row in range(1, 80):
        for col in range(1, 15):
            ws.cell(row=row, column=col).fill = PatternFill(fill_type='solid', fgColor='1E1E2F')
            ws.cell(row=row, column=col).font = Font(color='FFFFFF', size=10)
            ws.cell(row=row, column=col).alignment = Alignment(vertical='center', wrap_text=True)

    thin = Side(style='thin', color='3F4468')
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    for row in range(1, 80):
        for col in range(1, 15):
            ws.cell(row=row, column=col).border = border

    # Search controls
    ws['A4'] = 'Search'
    ws['B4'] = 'Category'
    ws['C4'] = 'Filter'
    ws['A5'] = 'python'
    ws['B5'] = 'All'
    ws['C5'] = 'Search by name, tags, or category'
    for cell in ws['A4:C5']:
        for c in cell:
            c.fill = PatternFill(fill_type='solid', fgColor='3B82F6')
            c.font = Font(bold=True, color='FFFFFF')

    # Catalog table
    ws['E4'] = 'Name'
    ws['F4'] = 'URL'
    ws['G4'] = 'Difficulty'
    ws['H4'] = 'Time'
    ws['I4'] = 'Category'
    ws['J4'] = 'Rating'
    ws['K4'] = 'Tags'
    for cell in ws['E4:K4']:
        for c in cell:
            c.fill = PatternFill(fill_type='solid', fgColor='3B82F6')
            c.font = Font(bold=True, color='FFFFFF')

    for idx, row in enumerate(RESOURCES, start=5):
        ws.cell(row=idx, column=5).value = row[0]
        ws.cell(row=idx, column=6).value = row[1]
        ws.cell(row=idx, column=7).value = row[2]
        ws.cell(row=idx, column=8).value = row[3]
        ws.cell(row=idx, column=9).value = row[4]
        ws.cell(row=idx, column=10).value = row[5]
        ws.cell(row=idx, column=11).value = row[6]

    # Search helper formulas
    ws['M4'] = 'Search Results'
    ws['M4'].font = Font(size=12, bold=True, color='E2E8F0')
    ws['M5'] = '=FILTER(E5:K22, ISNUMBER(SEARCH($A$5, E5:E22)) + ISNUMBER(SEARCH($A$5, K5:K22)) + (LOWER($B$5)=LOWER("All")) + (LOWER($B$5)=LOWER(I5:I22)), "No matches")'

    ws.auto_filter.ref = ws.dimensions
    ws.freeze_panes = 'A6'
    wb.save(WORKBOOK_PATH)

if __name__ == '__main__':
    build_workbook()
