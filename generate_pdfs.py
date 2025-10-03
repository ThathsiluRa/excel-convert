#!/usr/bin/env python3
"""
Generate per-employee A4 PDFs from the provided attendance .xls file.
- Reads `1AttendanceRecord.xls` in the current folder
- Detects the header row containing 'Employee ID'
- Builds a simple A4 PDF for each employee with:
  - A top dropdown (PDF form choice) for Employee ID (all IDs present)
  - A table of Date | SW - EW where each SW-EW cell is a dropdown populated with observed SW/EW values
- Outputs PDFs in `output/pdfs` and a `output/pdfs.zip` archive

Dependencies: pandas, xlrd>=2.0.1, reportlab, openpyxl
"""

from pathlib import Path
import pandas as pd
from reportlab.lib.pagesizes import A4
from reportlab.pdfgen import canvas
from reportlab.lib.units import mm
from reportlab.lib import colors
import zipfile
import io
import os

INPUT = Path('1AttendanceRecord.xls')
OUT_DIR = Path('output/pdfs')
OUT_ZIP = Path('output/pdfs.zip')

OUT_DIR.mkdir(parents=True, exist_ok=True)
Path('output').mkdir(exist_ok=True)

print('Reading', INPUT)
# read as raw to locate header row
xls = pd.read_excel(INPUT, header=None)
# find the row index that contains 'Employee ID'
header_row = None
for i, row in xls.iterrows():
    if row.astype(str).str.contains('Employee ID', case=False, na=False).any():
        header_row = i
        break
if header_row is None:
    raise SystemExit('Could not find header row containing "Employee ID"')
print('Detected header row at index', header_row)

# Read dataframe with header at header_row
df = pd.read_excel(INPUT, header=header_row)
# sometimes the following row contains subheaders like 'SW - EW' - drop rows that are all NaN in 'Employee ID' or where Employee ID is NaN
if 'Employee ID' not in df.columns:
    # try fallback by renaming first column
    df.columns = [str(c) for c in df.columns]

# Drop rows where Employee ID is NaN
if 'Employee ID' in df.columns:
    data = df[df['Employee ID'].notna()].copy()
else:
    # fallback - assume first column
    data = df[df.iloc[:,0].notna()].copy()
    data.rename(columns={data.columns[0]:'Employee ID'}, inplace=True)

# Identify the date columns: columns after Department (heuristic)
cols = list(data.columns)
print('Columns detected:', cols[:10], '...')
# Heuristic: first columns are Employee ID, Card No., Name, Department then dates
date_cols = []
for c in cols:
    # simple check: dates contain '/' or start with '20' (year)
    if isinstance(c, str) and ('/' in c or c.strip().startswith('20')):
        date_cols.append(c)

if not date_cols:
    # fallback: take all columns after 'Department' if present
    if 'Department' in cols:
        idx = cols.index('Department')
        date_cols = cols[idx+1:]
    else:
        # use all but first 4
        date_cols = cols[4:]

print('Date columns:', date_cols[:6], '... total', len(date_cols))

# Collect all SW/EW unique values for dropdown options
sw_values = set()
for c in date_cols:
    sw_values.update(data[c].dropna().astype(str).unique())
# sanitize options and sort
sw_options = sorted([s for s in sw_values if s and s.strip()!='nan'])
if not sw_options:
    sw_options = ['--:-- --:--']

# All employee IDs
emp_ids = data['Employee ID'].astype(str).unique().tolist()

# utility to sanitize filename
import re
def safe_fn(s):
    s = str(s)
    s = re.sub(r'[^0-9a-zA-Z\-_\. ]+', '_', s)
    return s[:180]

# PDF layout parameters
PAGE_WIDTH, PAGE_HEIGHT = A4
MARGIN_LEFT = 20 * mm
MARGIN_TOP = 20 * mm
LINE_HEIGHT = 8 * mm
FONT = 'Helvetica'
FONT_BOLD = 'Helvetica-Bold'

from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
# use standard fonts

print('Generating PDFs for', len(emp_ids), 'employees...')
created = []
for emp in emp_ids:
    emp_rows = data[data['Employee ID'].astype(str)==str(emp)]
    if emp_rows.empty:
        continue
    # pick first row as representative for name/department
    row0 = emp_rows.iloc[0]
    name = row0.get('Name') or row0.get('name') or ''
    dept = row0.get('Department','')

    fname = OUT_DIR / f"{safe_fn(emp)}.pdf"
    c = canvas.Canvas(str(fname), pagesize=A4)
    c.setAuthor('Attendance Splitter')
    c.setTitle(f'Attendance - {emp}')

    # header
    y = PAGE_HEIGHT - MARGIN_TOP
    c.setFont(FONT_BOLD, 14)
    c.drawString(MARGIN_LEFT, y, 'Attendance Record')
    y -= LINE_HEIGHT
    c.setFont(FONT, 10)
    c.drawString(MARGIN_LEFT, y, f'Employee: {emp}  Name: {name}  Department: {dept}')
    y -= LINE_HEIGHT * 1.2

    # Add a form choice (dropdown) for Employee ID at top right
    form = c.acroForm
    field_x = PAGE_WIDTH - MARGIN_LEFT - 80*mm
    field_y = PAGE_HEIGHT - MARGIN_TOP - 4*mm
    try:
        form.choice(name='employee_id', tooltip='Employee ID', x=field_x, y=field_y, width=70*mm, height=10*mm,
                    options=emp_ids, value=str(emp), borderStyle='solid')
    except Exception as e:
        # some versions may not support options list directly; fall back to text
        c.drawString(field_x, field_y + 12, f'Employee ID: {emp}')

    # Table header
    y -= LINE_HEIGHT
    c.setFont(FONT_BOLD, 11)
    c.drawString(MARGIN_LEFT, y, 'Date')
    c.drawString(MARGIN_LEFT + 60*mm, y, 'SW - EW')
    y -= LINE_HEIGHT * 0.8
    c.setFont(FONT, 10)

    # For each date, get the value for this employee (join rows if multiple — take first non-empty)
    for d in date_cols:
        if y < 50*mm:
            c.showPage()
            y = PAGE_HEIGHT - MARGIN_TOP
        date_label = str(d)
        # find first non-empty in emp_rows[d]
        try:
            val = emp_rows[d].dropna().astype(str).iloc[0]
        except Exception:
            # may be empty or column missing
            val = ''
        c.drawString(MARGIN_LEFT, y, date_label)
        # add dropdown for this SW/EW
        fieldname = f'sw_{safe_fn(emp)}_{safe_fn(date_label)}'
        fx = MARGIN_LEFT + 60*mm
        fy = y - 4
        # ensure at least one option
        options = sw_options if sw_options else ['']
        try:
            form.choice(name=fieldname, tooltip=f'SW - EW for {date_label}', x=fx, y=fy, width=70*mm, height=10*mm,
                        options=options, value=val if val else options[0], borderStyle='inset')
        except Exception as e:
            # fallback: draw text
            c.drawString(fx, y, val)
        y -= LINE_HEIGHT

    c.save()
    created.append(fname)

# Create ZIP
with zipfile.ZipFile(OUT_ZIP, 'w') as zf:
    for p in created:
        zf.write(p, arcname=p.name)

print('Created', len(created), 'PDFs and', OUT_ZIP)
print('Done.')
