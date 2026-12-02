"""Convert Banner Attendance Tracking exports into one row per student.

Install: python -m pip install openpyxl xlrd
Usage:   python banner_attendance_converter.py  (shows export instructions, then opens file and folder dialogs)
         python banner_attendance_converter.py export.xls [export2.xlsx ...]
         python banner_attendance_converter.py export.xls --output-dir "C:/Reports"
         python banner_attendance_converter.py export.xls --as-of 2026-12-01
         python banner_attendance_converter.py export.xls --withdrawn V00123456
The source files are never modified. In graphical mode, choose the output folder.
In command-line mode, outputs are saved beside the inputs unless --output-dir is supplied.
"""
import argparse
from collections import defaultdict
from datetime import date, datetime
from fractions import Fraction
from pathlib import Path
import math
import re
import xml.etree.ElementTree as ET
from zipfile import ZipFile
from tempfile import NamedTemporaryFile

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.utils.datetime import from_excel
from openpyxl.formatting.rule import FormulaRule
from openpyxl.worksheet.datavalidation import DataValidation

REQUIRED = ['Term Code', 'CRN', 'Student ID', 'Student Name', 'Meeting days',
            'Attendance Indicator', 'Authorized Absence']
STATUS = {
    'Present': ('E9F5EE', '176B50'),
    'Absent': ('FBE5E4', 'A52724'),
    'Notified absence': ('FFF0CC', '85580C'),
    'Not recorded': ('F2F4F6', '78838C'),
    'Future': ('EAF0F8', '61758C'),
}


def read_export(path):
    """Read the actual Banner headers, not hard-coded column numbers."""
    if path.suffix.lower() == '.xls':
        import xlrd
        book = xlrd.open_workbook(str(path))
        sheet = book.sheet_by_name('Exported Data') if 'Exported Data' in book.sheet_names() else book.sheet_by_index(0)
        rows = [sheet.row_values(i) for i in range(sheet.nrows)]
        # Honor the source workbook's Excel date system.
        if rows and 'Meeting days' in rows[0]:
            col = rows[0].index('Meeting days')
            for row in rows[1:]:
                if isinstance(row[col], (int, float)) and row[col]:
                    row[col] = xlrd.xldate_as_datetime(row[col], book.datemode)
        return rows
    if path.suffix.lower() == '.xlsx':
        book = load_workbook(path, read_only=True, data_only=True)
        try:
            sheet = book['Exported Data'] if 'Exported Data' in book.sheetnames else book.active
            sheet.reset_dimensions()
            rows = [list(r) for r in sheet.values]
            if rows and 'Meeting days' in rows[0]:
                col = rows[0].index('Meeting days')
                for row in rows[1:]:
                    if isinstance(row[col], (int, float)) and row[col]:
                        row[col] = from_excel(row[col], book.epoch)
            return rows
        finally:
            book.close()
    raise ValueError('Expected an .xls or .xlsx file')


def text(value):
    return str(value).strip() if value is not None else ''


def day(value):
    if isinstance(value, datetime): return value.date()
    if isinstance(value, date): return value
    if isinstance(value, (int, float)): return from_excel(value).date()
    for fmt in ('%Y-%m-%d', '%m/%d/%Y', '%m/%d/%y', '%Y-%m-%d %H:%M:%S'):
        try: return datetime.strptime(text(value), fmt).date()
        except ValueError: pass
    raise ValueError(f'Unrecognized meeting date: {value!r}')


def name_key(name):
    # Banner exports full names, not a separate last-name field. Skip suffixes.
    words = name.split()
    while len(words) > 1 and words[-1].lower().rstrip('.') in {'jr', 'sr', 'ii', 'iii', 'iv', 'v', 'vi'}:
        words.pop()
    return (words[-1].casefold() if words else '', name.casefold())


def classify(indicator, authorized, meeting_day, as_of):
    indicator = text(indicator).casefold()
    authorized = text(authorized).casefold()
    if authorized not in ('', 'no', 'yes', 'n', 'y', 'false', 'true', '0', '1'):
        raise ValueError(f'Unrecognized Authorized Absence: {authorized!r}')
    if meeting_day > as_of:
        if indicator:
            raise ValueError(f'Attendance already recorded for {meeting_day}, after as-of date {as_of}.')
        return 'Future'
    if indicator in ('absent', 'notified absence', 'authorized absence'):
        return 'Notified absence' if authorized in ('yes', 'y', 'true', '1') or indicator != 'absent' else 'Absent'
    if indicator == 'present': return 'Present'
    if not indicator: return 'Not recorded'
    raise ValueError(f'Unrecognized Attendance Indicator: {indicator!r}; review the export.')


def cache_formulas(path, values):
    """Store independently computed Excel formula caches for preview applications.
    Excel still recalculates the actual formulas on open or after an edit.
    Only the single output worksheet is patched; original styles remain intact.
    """
    # Use text replacement for formula cells to preserve all XML namespaces.
    with NamedTemporaryFile(dir=path.parent, suffix='.xlsx', delete=False) as tmp:
        tmp_path = Path(tmp.name)
    try:
        with ZipFile(path) as src, ZipFile(tmp_path, 'w') as dst:
            for item in src.infolist():
                payload = src.read(item.filename)
                if item.filename == 'xl/worksheets/sheet1.xml':
                    xml = payload.decode('utf-8')
                    for address, value in values.items():
                        pattern = r'(<c\b[^>]*\br="' + re.escape(address) + r'"[^>]*>.*?<f[^>]*>.*?</f>)<v(?:\s*/>|>.*?</v>)'
                        if value is None:
                            # Empty result should be a string, not an Excel number.
                            pattern_cell = r'(<c\b[^>]*\br="' + re.escape(address) + r'"[^>]*)(>)'
                            xml = re.sub(pattern_cell, lambda m: re.sub(r' t="[^"]*"', '', m[1]) + ' t="str"' + m[2], xml, count=1)
                            rendered = ''
                        else: rendered = str(value)
                        xml, n = re.subn(pattern, lambda m: m[1] + '<v>' + rendered + '</v>', xml, count=1, flags=re.S)
                        if n != 1: raise RuntimeError(f'Unable to cache formula {address}')
                    ET.fromstring(xml)  # Validate XML before replacing workbook.
                    payload = xml.encode('utf-8')
                dst.writestr(item, payload)
        tmp_path.replace(path)
    finally:
        tmp_path.unlink(missing_ok=True)


def convert(path, rows=None, as_of=None, withdrawn=(), output=None):
    path = Path(path)
    as_of = as_of or date.today()
    rows = read_export(path) if rows is None else rows
    if not rows: raise ValueError('The export is empty')
    headers = [text(x) for x in rows[0]]
    missing = set(REQUIRED) - set(headers)
    if missing: raise ValueError(f'Missing Banner columns: {sorted(missing)}')
    col = {h: headers.index(h) for h in REQUIRED}
    names, records, dates, classes = {}, {}, set(), set()
    for row in rows[1:]:
        if not any(text(x) for x in row): continue
        def get(key): return row[col[key]]
        sid = text(get('Student ID'))
        name = text(get('Student Name'))
        if not sid or not name: raise ValueError('A student row has a missing ID or name')
        meeting = day(get('Meeting days'))
        classes.add((text(get('Term Code')), text(get('CRN'))))
        if sid in names and names[sid] != name: raise ValueError(f'Conflicting names for {sid}')
        names[sid] = name
        dates.add(meeting)
        key = (sid, meeting)
        if key in records:
            raise ValueError(f'Multiple records for student {sid} on {meeting}; review same-day sessions before converting.')
        records[key] = classify(get('Attendance Indicator'), get('Authorized Absence'), meeting, as_of)
    if len(classes) != 1: raise ValueError('Expected exactly one class/CRN per file')
    if not names or not dates: raise ValueError('No attendance records found')
    term, crn = next(iter(classes))
    days = sorted(dates)
    withdrawn = set(withdrawn)
    if withdrawn - names.keys(): raise ValueError(f'Unknown withdrawn IDs: {sorted(withdrawn - names.keys())}')
    students = sorted(names, key=lambda sid: (name_key(names[sid]), sid))
    recorded_days = {d for (sid, d), val in records.items() if val in ('Present', 'Absent', 'Notified absence')}
    future = sum(d > as_of for d in days)
    unrecorded = len(days) - len(recorded_days) - future
    course_match = re.search(r'([A-Z]+)_(\d+)_(\d+)', path.stem, re.I)
    course = f'{course_match[1]} {course_match[2]}-{course_match[3]}' if course_match else f'CRN {crn}'
    title = f'{course} | Attendance | Term {term}'
    output = Path(output) if output else path.with_name(path.stem + '_Attendance_Report.xlsx')
    if output.resolve() == path.resolve(): raise ValueError('Output cannot overwrite the input')

    wb = Workbook(); ws = wb.active; ws.title = 'Attendance'
    ws.sheet_view.showGridLines = False
    ws.freeze_panes = 'D6'
    end = 3 + len(days)
    last_col = get_column_letter(end)
    navy, teal, gray = '17364D', 'D8F0ED', '667681'
    fill = lambda c: PatternFill('solid', fgColor=c)
    def merged(row, msg, color=gray, bg=None, size=11, bold=False):
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=end)
        c=ws.cell(row,1,msg); c.font=Font(name='Calibri', size=size, color=color, bold=bold)
        c.alignment=Alignment(vertical='center')
        if bg:
            for cell in ws[row][:end]: cell.fill=fill(bg)
    merged(1,title,'FFFFFF',navy,16,True); ws.row_dimensions[1].height=32
    merged(2,f'{len(students)} students | {len(recorded_days)} recorded class dates | {unrecorded} unrecorded past dates | {future} future dates');ws.row_dimensions[2].height=21
    merged(3,'Present and Notified absence count as attended; Absent counts against attendance. Not recorded and Future are excluded.');ws.row_dimensions[3].height=21
    merged(4,'Banner-style: round individual percentages upward to whole %. As of '+as_of.isoformat()+'. Withdrawals are marked only if supplied.','995B12');ws.row_dimensions[4].height=21
    for j,value in enumerate(['Student Name','Attendance %','Student ID']+days,1):
        c=ws.cell(5,j,value);c.fill=fill(navy);c.font=Font(name='Calibri',bold=True,color='FFFFFF',size=11);c.alignment=Alignment(horizontal='left' if j==1 else 'center',vertical='center',wrap_text=True)
        if j>=4: c.number_format='mmm d, yyyy'
    ws.row_dimensions[5].height=28
    ws.column_dimensions['A'].width=max(36,max(len(x) for x in names.values())+5)
    ws.column_dimensions['B'].width=17;ws.column_dimensions['C'].width=16
    for j in range(4,end+1):ws.column_dimensions[get_column_letter(j)].width=14
    caches={}; per_student={}; active_rows=[]
    for i,sid in enumerate(students,6):
        name=names[sid]+(' (Withdrawn)' if sid in withdrawn else '')
        ws.cell(i,1,name);ws.cell(i,3,sid)
        for j in (1,3):
            c=ws.cell(i,j);c.font=Font(name='Calibri',size=11,color='236B50' if j==3 else ('995B12' if sid in withdrawn else '243746'));c.alignment=Alignment(vertical='center');c.fill=fill('F4F7FA' if i%2 else 'FFFFFF')
        vals=[]
        for j,d in enumerate(days,4):
            value=records.get((sid,d),'Future' if d>as_of else 'Not recorded');vals.append(value)
            c=ws.cell(i,j,value);bg,fg=STATUS[value];c.fill=fill(bg);c.font=Font(name='Calibri',size=10,color=fg);c.alignment=Alignment(horizontal='center',vertical='center',wrap_text=True)
        rng=f'D{i}:{last_col}{i}'
        present=f'COUNTIF({rng},"Present")+COUNTIF({rng},"Notified absence")'
        denom=f'{present}+COUNTIF({rng},"Absent")'
        c=ws.cell(i,2,f'=IFERROR(ROUNDUP(100*({present})/({denom}),0)/100,"")');c.number_format='0%';c.fill=fill(teal);c.font=Font(name='Calibri',bold=True,color='000000');c.alignment=Alignment(horizontal='center',vertical='center')
        attended=vals.count('Present')+vals.count('Notified absence');total=attended+vals.count('Absent')
        val=Fraction(math.ceil(Fraction(100*attended,total)),100) if total else None
        per_student[sid]=val;caches[f'B{i}']=float(val) if val is not None else None
        if sid not in withdrawn:active_rows.append(i)
        ws.row_dimensions[i].height=32
    last=5+len(students);ws.auto_filter.ref=f'A5:{last_col}{last}'
    # Make attendance edits easy and preserve the color semantics after edits.
    area=f'D6:{last_col}{last}'
    validation=DataValidation(type='list',formula1='"'+','.join(STATUS)+'"',allow_blank=True);validation.showErrorMessage=True;validation.errorTitle='Invalid attendance status';validation.error='Choose a status from the dropdown.';ws.add_data_validation(validation);validation.add(area)
    for value,(bg,fg) in STATUS.items():
        ws.conditional_formatting.add(area,FormulaRule(formula=[f'D6="{value}"'],fill=fill(bg),font=Font(color=fg)))
    def average(row,label,indices,comment):
        ws.cell(row,1,label); refs=','.join(f'B{i}' for i in indices)
        c=ws.cell(row,2,f'=IFERROR(AVERAGE({refs}),"")' if refs else '=IFERROR(0/0,"")');c.number_format='0.0%';c.fill=fill(teal);c.alignment=Alignment(horizontal='center',vertical='center');c.font=Font(name='Calibri',bold=True,size=12,color='000000')
        ws.cell(row,3,comment);ws.cell(row,3).font=Font(name='Calibri',italic=True,color=gray,size=10)
        ws.cell(row,1).font=Font(name='Calibri',bold=True,size=12,color=navy)
        for j in range(1,4):ws.cell(row,j).border=Border(top=Side(style='thin',color='9CADBA'))
        ws.row_dimensions[row].height=25
        values=[per_student[students[i-6]] for i in indices if per_student[students[i-6]] is not None]
        result=float(sum(values)/len(values)) if values else None
        caches[f'B{row}']=result;return result
    avg=average(last+2,f'Class average (all {len(students)})',list(range(6,last+1)),'All recorded students')
    footer=last+3
    if withdrawn:
        average(footer,f'Class average (active {len(active_rows)})',active_rows,'Excludes supplied withdrawals');footer+=1
    merged(footer,f'Source: {path.name} | CRN {crn}. No portal summary supplied for comparison; calculated from exported records.');ws.row_dimensions[footer].height=22
    wb.save(output);cache_formulas(output,caches)
    # Independently check that all formula results were written correctly.
    check=load_workbook(output,data_only=True);sh=check.active
    for addr,expected in caches.items():
        actual=sh[addr].value
        if expected is None:
            assert actual in (None,''),(addr,actual,expected)
        else: assert isinstance(actual,(int,float)) and abs(actual-expected)<1e-12,(addr,actual,expected)
    check.close()
    result={'students':len(students),'scheduled':len(days),'recorded':len(recorded_days),'unrecorded':unrecorded,'future':future,'average':avg,'output':str(output)}
    print(result);return result


def show_export_instructions(root):
    """Show a startup guide before prompting for an exported file."""
    import tkinter as tk
    from tkinter import ttk

    window = tk.Toplevel(root)
    window.withdraw()
    window.title('Banner Attendance Converter - Getting Started')
    window.resizable(False, False)
    proceed = False

    def close(continue_to_converter=False):
        nonlocal proceed
        proceed = continue_to_converter
        window.destroy()

    panel = ttk.Frame(window, padding=24)
    panel.pack(fill='both', expand=True)
    ttk.Label(panel, text='Banner Attendance Converter',
              font=('Segoe UI', 17, 'bold')).pack(anchor='w')
    ttk.Label(panel, text='This tool converts Banner attendance records into a clear, easy-to-read Excel report, with attendance for each session, individual attendance percentages, and an overall class attendance summary.',
              wraplength=525, justify='left').pack(anchor='w', fill='x', pady=(10, 8))
    ttk.Label(panel, text='Before you begin, download your course attendance records from Banner by following the instructions in Step 1 below. Once the file has been downloaded, click Continue to proceed.',
              wraplength=525, justify='left').pack(anchor='w', fill='x')
    ttk.Label(panel, text='Step 1: Export attendance from Banner',
              font=('Segoe UI', 11, 'bold')).pack(anchor='w', pady=(16, 8))

    instructions = (
        'Log in to Banner Faculty Self-Service.',
        'Open Attendance Tracking.',
        'Select your course and click Take Roll.',
        'Open the Tools menu (gear on top right) and select Export Template.',
        'In the export wizard, choose Excel, All Students, and All Meeting Days (for the entire semester).',
        'Click Export and save the downloaded Excel file. You do not need to edit the file.',
    )
    for number, instruction in enumerate(instructions, start=1):
        row = ttk.Frame(panel)
        row.pack(fill='x', pady=3)
        ttk.Label(row, text=f'{number}.', width=3).pack(side='left', anchor='n')
        ttk.Label(row, text=instruction, wraplength=500,
                  justify='left').pack(side='left', fill='x', expand=True)

    ttk.Separator(panel).pack(fill='x', pady=15)
    ttk.Label(panel, text='Step 2: Convert your attendance report',
              font=('Segoe UI', 11, 'bold')).pack(anchor='w', pady=(0, 7))
    ttk.Label(panel, text='Click Continue, select the exported Excel file (.xls or .xlsx), then select a folder for the formatted attendance report. The original file will not be modified.',
              wraplength=525, justify='left').pack(anchor='w', fill='x')
    ttk.Label(panel, text='Student data is processed locally on your computer.',
              wraplength=525, justify='left').pack(anchor='w', pady=(10, 0))

    buttons = ttk.Frame(panel)
    buttons.pack(fill='x', pady=(20, 0))
    continue_button = ttk.Button(buttons, text='Continue', command=lambda: close(True))
    continue_button.pack(side='right', padx=(10, 0))
    ttk.Button(buttons, text='Cancel', command=close).pack(side='right')
    window.protocol('WM_DELETE_WINDOW', close)
    window.bind('<Escape>', lambda event: close())
    window.bind('<Return>', lambda event: close(True))
    window.update_idletasks()
    width, height = window.winfo_reqwidth(), window.winfo_reqheight()
    x = max(0, (window.winfo_screenwidth() - width) // 2)
    y = max(0, (window.winfo_screenheight() - height) // 2)
    window.geometry(f'+{x}+{y}')
    window.deiconify()
    window.lift()
    window.wait_visibility()
    window.grab_set()
    continue_button.focus_set()
    root.wait_window(window)
    return proceed


def choose_and_convert(as_of=None, withdrawn=(), output_dir=None):
    """Use native file/folder dialogs when no input file is provided."""
    import tkinter as tk
    from tkinter import filedialog, messagebox

    root = tk.Tk()
    root.withdraw()
    try:
        if not show_export_instructions(root):
            print('Cancelled: startup instructions closed.')
            return None
        selected = filedialog.askopenfilename(
            parent=root,
            title='Select the attendance file exported from Banner',
            filetypes=[('Excel files', '*.xls *.xlsx'),
                       ('Excel 97-2003 files', '*.xls'),
                       ('Excel workbooks', '*.xlsx')],
        )
        if not selected:
            print('Cancelled: no input file selected.')
            return None
        path = Path(selected)
        if output_dir is None:
            folder = filedialog.askdirectory(
                parent=root,
                title='Select the folder to save the attendance report',
                initialdir=str(path.parent),
                mustexist=True,
            )
            if not folder:
                print('Cancelled: no output folder selected.')
                return None
            output_dir = Path(folder)
        output = Path(output_dir) / (path.stem + '_Attendance_Report.xlsx')
        if output.exists() and not messagebox.askyesno(
            'Replace existing report?',
            f'This report already exists:\n{output}\n\nReplace it?',
            parent=root,
        ):
            print('Cancelled: existing report was not replaced.')
            return None
        try:
            result = convert(path, as_of=as_of, withdrawn=withdrawn, output=output)
        except Exception as exc:
            messagebox.showerror('Attendance conversion failed', str(exc), parent=root)
            raise
        messagebox.showinfo(
            'Attendance report created',
            f'The report was saved successfully:\n\n{output}',
            parent=root,
        )
        return result
    finally:
        root.destroy()


def main():
    parser=argparse.ArgumentParser(description=__doc__,formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument('files',nargs='*',type=Path,help='Banner exports; omit to open graphical file/folder dialogs')
    parser.add_argument('--output-dir',type=Path,help='Optional existing destination folder')
    parser.add_argument('--as-of',type=date.fromisoformat,default=date.today(),help='Report cut-off date (YYYY-MM-DD)')
    parser.add_argument('--withdrawn',nargs='*',default=[],help='Optional withdrawn student IDs; use one class per command with this option')
    args=parser.parse_args()
    if args.output_dir is not None and not args.output_dir.is_dir():
        parser.error('--output-dir must be an existing directory')
    if not args.files:
        choose_and_convert(as_of=args.as_of, withdrawn=args.withdrawn, output_dir=args.output_dir)
        return
    for path in args.files:
        output = args.output_dir / (path.stem + '_Attendance_Report.xlsx') if args.output_dir is not None else None
        convert(path,as_of=args.as_of,withdrawn=args.withdrawn,output=output)

if __name__=='__main__': main()
