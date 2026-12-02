Convert Banner Attendance Tracking exports into one row per student.

Install: python -m pip install openpyxl xlrd
Usage:   python banner_attendance_converter.py  (shows export instructions, then opens file and folder dialogs)
         python banner_attendance_converter.py export.xls [export2.xlsx ...]
         python banner_attendance_converter.py export.xls --output-dir "C:/Reports"
         python banner_attendance_converter.py export.xls --as-of 2026-12-01
         python banner_attendance_converter.py export.xls --withdrawn V00123456
The source files are never modified. In graphical mode, choose the output folder.
In command-line mode, outputs are saved beside the inputs unless --output-dir is supplied.
