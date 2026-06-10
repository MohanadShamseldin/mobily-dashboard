import json, re, os
from datetime import datetime
import pandas as pd

EXCEL_FILE = "IT_acceptance_progress.xlsx"
HTML_TMPL  = "index.html"
OUTPUT_DIR = "dist"

def ex_date(val):
    if pd.isna(val) or str(val).strip() in ('nan',''):
        return ''
    try: return pd.to_datetime(val).strftime('%d-%b-%Y')
    except: return str(val).strip()

def fmt_month(ds):
    if not ds: return None
    try: return datetime.strptime(ds,'%d-%b-%Y').strftime('%Y-%m')
    except: return None

def calc_aging(rfit, fs):
    if fs=='Accepted' or not rfit: return None
    try: return (datetime.now()-datetime.strptime(rfit,'%d-%b-%Y')).days
    except: return None

def slim(d):
    return {k:v for k,v in d.items() if v is not None and v!='' and v is not False}

def col(r, *keys):
    for k in keys:
        v = r.get(k)
        if v and str(v).strip() not in ('nan',''):
            return str(v).strip()
    return ''

# Parse each sheet (uses same logic as your portal's parseWorkbook)
xl = pd.ExcelFile(EXCEL_FILE)

# ... (full parse functions — same as your existing Python scripts)

# Replace JSON blocks in HTML
with open(HTML_TMPL,'r',encoding='utf-8') as f:
    html = f.read()

for bid, data in [('d-ibs',ibs_data),('d-rel',rel_data),('d-hw',hw_data),('d-sw',sw_data)]:
    tag = f'<script type="application/json" id="{bid}">'
    si  = html.index(tag) + len(tag)
    ei  = html.index('</script>', si)
    html = html[:si] + json.dumps(data, ensure_ascii=True, separators=(',',':')) + html[ei:]

html = re.sub(r'var dateStr="[^"]*"',
              f'var dateStr="{datetime.now().strftime("%d %b %Y")}"', html)

os.makedirs(OUTPUT_DIR, exist_ok=True)
with open(f'{OUTPUT_DIR}/index.html','w',encoding='utf-8') as f:
    f.write(html)
print("Done!")
