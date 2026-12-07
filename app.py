import streamlit as st
import pandas as pd
import pypdf
import re
from datetime import datetime
import io
import csv
import requests
import os
import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter

st.set_page_config(page_title="Liquors Ventures Analytics", layout="wide")

st.markdown("""
<style>
    .header-box {
        background: linear-gradient(135deg, #1e1b4b 0%, #312e81 100%);
        color: white;
        padding: 16px 22px;
        border-radius: 12px;
        margin-bottom: 12px;
    }
    .custom-table {
        width: 100%;
        border-collapse: collapse;
        margin-bottom: 25px;
        font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, Helvetica, Arial, sans-serif;
    }
    .custom-table th.sec-header {
        background-color: #194863 !important;
        color: #ffffff !important;
        text-align: left;
        padding: 10px 14px;
        font-size: 15px;
        font-weight: bold;
        border: 1px solid #194863;
    }
    .custom-table th.col-header {
        background-color: #32749A !important;
        color: #ffffff !important;
        padding: 8px 12px;
        font-size: 13px;
        font-weight: bold;
        border: 1px solid #32749A;
    }
    .custom-table td {
        padding: 8px 12px;
        font-size: 13px;
        border: 1px solid #d5e0e8;
    }
    .custom-table tr.even-row td {
        background-color: #f3f7fa !important;
        color: #17364a;
    }
    .custom-table tr.odd-row td {
        background-color: #ffffff !important;
        color: #17364a;
    }
    .pos-val {
        color: #17643a !important;
        font-weight: bold;
    }
    .neg-val {
        color: #a12626 !important;
        font-weight: bold;
    }
    .custom-table tr.total-row td {
        font-weight: bold;
        background-color: #dceaf3 !important;
        border-top: 2px solid #9bb8ca;
        color: #17364a;
    }
</style>
""", unsafe_allow_html=True)

# Helper function to convert any dirty string into a safe float
def clean_numeric_val(val):
    if val is None or pd.isna(val) or val == '':
        return 0.0
    if isinstance(val, (int, float)):
        return float(val)
    s = str(val).strip()
    cleaned = re.sub(r'[^\d.-]', '', s)
    try:
        return float(cleaned) if cleaned else 0.0
    except Exception:
        return 0.0

def safe_currency(val):
    v = clean_numeric_val(val)
    return f"${v:,.2f}"

# -------------------------------------------------------------
# 1. Automatic PDF Parsing Engine (Pulls Sundays from POS PDF)
# -------------------------------------------------------------
@st.cache_data(show_spinner=False)
def parse_sundays_from_pdf_bytes(pdf_bytes):
    reader = pypdf.PdfReader(io.BytesIO(pdf_bytes))
    records = []
    
    for page in reader.pages:
        text = page.extract_text()
        if not text:
            continue
            
        date_match = re.search(r'Date\s*[:\|]?\s*(\d{1,2}/\d{1,2}/\d{4})', text)
        if not date_match:
            date_match = re.search(r'(\d{2}/\d{2}/\d{4})', text)
            
        if date_match:
            date_str = date_match.group(1)
            try:
                dt = datetime.strptime(date_str, "%m/%d/%Y")
            except Exception:
                continue
            
            # Python weekday 6 = Sunday
            if dt.weekday() == 6:
                vape_val = 0.0
                vape_match = re.search(r'VAPE\s*[:\|]?\s*\$?\s*([0-9,]+\.\d{2})', text)
                if vape_match:
                    vape_val = float(vape_match.group(1).replace(',', ''))
                
                total_val = 0.0
                tender_split = text.split('Tender Collected')
                if len(tender_split) > 1:
                    above_tender = tender_split[0].strip()
                    lines = above_tender.splitlines()
                    last_line = lines[-1]
                    nums = re.findall(r'\$([0-9,]+\.\d{2})', last_line)
                    if nums:
                        total_val = float(nums[0].replace(',', ''))
                
                records.append({
                    'Date': dt.strftime('%m/%d/%Y'),
                    'Gross_Total': total_val,
                    'Vape_Sales': vape_val,
                    'Net_Alcohol': total_val - vape_val
                })
                
    df = pd.DataFrame(records, columns=['Date', 'Gross_Total', 'Vape_Sales', 'Net_Alcohol']).drop_duplicates(subset=['Date'])
    return df

# -------------------------------------------------------------
# 2. Resilient Google Sheet / CSV Loader
# -------------------------------------------------------------
SHEET_ID = "1NYSifzt4YDDZUkHviAD7bjBSFqbAJCR6vXBoXmHzIv0"
URL_CANDIDATES = [
    f"https://docs.google.com/spreadsheets/d/{SHEET_ID}/export?format=csv&gid=0",
    f"https://docs.google.com/spreadsheets/d/{SHEET_ID}/gviz/tq?tqx=out:csv&gid=0",
    f"https://docs.google.com/spreadsheets/d/{SHEET_ID}/gviz/tq?tqx=out:csv&sheet=Weekly%20KPIs"
]

def parse_kpi_text(raw_text):
    if "<!DOCTYPE html>" in raw_text or "<html" in raw_text.lower():
        return None, "Google returned an HTML login page instead of spreadsheet data."
    
    lines = raw_text.strip().splitlines()
    header_idx = None
    for idx, line in enumerate(lines[:20]):
        row = list(csv.reader([line]))[0] if line else []
        clean_tokens = [c.strip() for c in row]
        if 'Date' in clean_tokens:
            header_idx = idx
            break
            
    if header_idx is None:
        return None, "Could not locate 'Date' header row in Google Sheet data."
        
    df = pd.read_csv(io.StringIO(raw_text), skiprows=header_idx)
    df.columns = [str(c).strip() for c in df.columns]
    
    if 'Date' not in df.columns:
        return None, "Header found, but 'Date' column is missing."
        
    df['Date'] = pd.to_datetime(df['Date'], errors='coerce')
    df = df.dropna(subset=['Date']).sort_values('Date').reset_index(drop=True)
    return df, None

@st.cache_data(ttl=300)
def fetch_online_kpis():
    headers = {
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/115.0.0.0 Safari/537.36"
    }
    for url in URL_CANDIDATES:
        try:
            resp = requests.get(url, headers=headers, timeout=12)
            if resp.status_code == 200 and "Date" in resp.text:
                return resp.text, None, datetime.now().astimezone().isoformat(timespec="seconds")
        except Exception:
            continue
    return None, "Could not connect to Google Sheet via export endpoints.", None

# -------------------------------------------------------------
# NEW: Monthly reporting — exact POS calendar dates, separate from quarterly KPIs.
# Prior-year Sundays were closed for the approved 2026 vs 2025 comparison.
# -------------------------------------------------------------
def parse_monthly_pos(pdf_bytes, start, end):
    reader = pypdf.PdfReader(io.BytesIO(pdf_bytes))
    for page in reader.pages:
        text = page.extract_text() or ''
        if 'Sales By Department' not in text or 'Tender Collected' not in text:
            continue
        header, body = text.split('Sales By Department', 1)
        match = re.search(r'Date\s*(\d{1,2}/\d{1,2}/\d{4})\s*-\s*(\d{1,2}/\d{1,2}/(?:\d\s*){3}\d)', header)
        if not match:
            raise ValueError('POS date range not found.')
        dates = [datetime.strptime(re.sub(r'\s+', '', x), '%m/%d/%Y').date() for x in match.groups()]
        if dates != [start, end]:
            raise ValueError(f'Expected {start} through {end}; found {dates[0]} through {dates[1]}.')
        body = body.split('Tender Collected', 1)[0]
        totals = re.findall(r'^\s*\$([\d,]+\.\d{2})\s+\$[\d,]+\.\d{2}\s+\$[\d,]+\.\d{2}', body, re.M)
        if len(totals) != 1:
            raise ValueError('Could not uniquely identify department sales total.')
        def department(name):
            m = re.search(r'^' + re.escape(name) + r'\s*\$([\d,]+\.\d{2})', body, re.M | re.I)
            return float(m.group(1).replace(',', '')) if m else 0.0
        gross = float(totals[0].replace(',', ''))
        vape = department('VAPE')
        if not 0 <= vape <= gross:
            raise ValueError('Invalid vape total.')
        return {'Gross': gross, 'Vape': vape, 'Non-vape': gross-vape,
                'Spirits / Liquors': department('Spirits / Liquors'), 'Wine': department('WINE')}
    raise ValueError('Department sales report not found.')



def monthly_rows(curr, prev, sundays):
    # Add Sunday vape back after deducting gross Sundays and all vape to avoid double counting.
    sg = round(sum(r['Gross'] for r in sundays), 2)
    sv = round(sum(r['Vape'] for r in sundays), 2)
    g, v, pg, pv = curr['Gross'], curr['Vape'], prev['Gross'], prev['Vape']
    return [("Total store sales (reported)", pg, g),
            ("Less: Sunday sales", 0, -sg),
            ("Adjusted total (Mon–Sat, incl. vape)", pg, g-sg),
            ("Less: Vape sales (all month)", -pv, -v),
            ("Add: Sunday vape overlap", 0, sv),
            ("Core business (Mon–Sat, no vape)", pg-pv, g-sg-v+sv),
            ("Vape sales (Mon–Sat)", pv, v-sv)]


# NEW: Monthly reports load from the local archive; uploads are temporary overrides.
# Keep confidential PDFs out of public repositories.
def render_monthly_report():
    import calendar
    from datetime import date
    from pathlib import Path
    st.subheader('Monthly Liquor Store Sales')
    year=2026  # Existing approved comparison; prior-year Sundays assumed closed.
    # Match the existing Quarterly reporting filters and native toggle.
    with st.container(border=True):
        st.markdown("**Reporting filters**")
        left, right = st.columns([3, 1])
        with left:
            month=st.selectbox('Month (2026)',range(1,13),index=10,format_func=lambda m:calendar.month_name[m])
        with right:
            adjusted=st.toggle('Apples-to-Apples', value=True, key='monthly_adjust')
        st.caption(f'{calendar.month_name[month]} {year} · Comparing with {calendar.month_name[month]} {year-1}')
    prior=year-1
    next_month=month%12+1
    next_year=prior+(month==12)
    old,new,future=(f'{calendar.month_name[m]} {y}' for y,m in [(prior,month),(year,month),(next_year,next_month)])
    st.caption('2026 vs 2025 • exact POS sales • prior-year Sundays assumed closed')
    archive_root=APP_ROOT/'report_archive'/'monthly'
    legacy_root=APP_ROOT/'monthly_archive'
    def load(y,m,label):
        upload=st.sidebar.file_uploader(label,type=['pdf'],key=f'monthly_{y}_{m}')
        filename=f'{y}_{m:02d}.pdf'
        path=first_archive_file([archive_root/str(y)/'source'/filename, legacy_root/str(y)/filename])
        if path is None: path=archive_root/str(y)/'source'/filename
        if upload is not None:
            data=upload.getvalue(); st.sidebar.info('Manual upload (not saved)')
        elif path.is_file():
            data=path.read_bytes(); st.sidebar.success(f'Archived: {path.name}')
        else:
            st.sidebar.warning(f'Missing: {path.name}'); return None
        return parse_monthly_pos(data,date(y,m,1),date(y,m,calendar.monthrange(y,m)[1]))
    try:
        curr=load(year,month,f'{new} POS PDF')
        prev=load(prior,month,f'{old} POS PDF')
        ref=load(next_year,next_month,f'{future} reference PDF')
        sources={}
        expected=set()
        if adjusted:
            uploads=st.sidebar.file_uploader('Current month Sunday POS PDFs',type=['pdf'],accept_multiple_files=True,key=f'sundays_{year}_{month}')
            expected={date(year,month,d) for d in range(1,calendar.monthrange(year,month)[1]+1) if date(year,month,d).weekday()==6}
            sunday_dirs=[legacy_root/str(year)/'sundays', archive_root/str(year)/'source'/'sundays']
            sources={}
            # New archive takes precedence for each Sunday; never sum duplicates.
            sunday_files={p.name:p for folder in sunday_dirs for p in sorted(folder.glob(f'{year}_{month:02d}_*.pdf'))}
            for path in sorted(sunday_files.values()):
                day=datetime.strptime(path.stem,'%Y_%m_%d').date()
                if day not in expected: raise ValueError(f'Unexpected archived Sunday: {day}')
                sources[day]=path.read_bytes()
            # Display Sunday archive status in the sidebar only.
            if sources:
                st.sidebar.success(f'Archived: {len(sources)} Sunday PDFs')
            else:
                st.sidebar.warning('Sunday archive missing')
            seen=set()
            for upload in uploads or []:
                data=upload.getvalue()
                text=pypdf.PdfReader(io.BytesIO(data)).pages[0].extract_text() or ''
                match=re.search(r'Date\s*(\d{1,2}/\d{1,2}/\d{4})',text)
                if not match: raise ValueError('Sunday date missing')
                day=datetime.strptime(match.group(1),'%m/%d/%Y').date()
                if day not in expected or day in seen: raise ValueError(f'Unexpected or duplicate Sunday: {day}')
                seen.add(day); sources[day]=data
            if uploads: st.sidebar.info('Manual Sunday uploads (not saved)')
        show_data_health([(curr is not None, f'{new} POS report available'), (prev is not None, f'{old} POS report available'), (ref is not None, f'{future} reference report available'), (set(sources)==expected, f'{len(sources)} of {len(expected)} Sunday reports available' if adjusted else 'Sunday adjustments disabled')], 'Monthly source health')
        if any(x is None for x in (curr,prev,ref)) or set(sources)!=expected:
            st.info(f'Monthly archive incomplete. Expected {len(expected)} Sunday reports.'); return
        curr_s=[(day,parse_monthly_pos(data,day,day)) for day,data in sorted(sources.items())]
        prev_s=[]
        rows=monthly_rows(curr,prev,[r for _,r in curr_s])
        # Sunday vape is added back after subtracting both gross Sundays and full-month vape.
        def values(p,s):
            g,v = p['Gross'],p['Vape']
            sg,sv = (round(sum(r[k] for _,r in s),2) for k in ('Gross','Vape'))
            if not (0 <= sv <= sg <= g and sv <= v <= g): raise ValueError('Sunday or vape totals exceed monthly totals.')
            return [g,-sg,g-sg,-v,sv,g-sg-v+sv]
        p,c = values(prev,prev_s),values(curr,curr_s)
        # Monthly scorecard: presentation only; reuse the approved POS reconciliation.
        with st.container(border=True):
            st.subheader('Apples-to-Apples Monthly Scorecard')
            st.caption(f'{new} vs {old} · ' + ('ON · Monday–Saturday comparison · prior-year Sundays assumed closed' if adjusted else 'OFF · full-month reported sales'))
            cols = st.columns(4)
            for col, idx, label in zip(cols, [0, 1, 2, 5], [
                'Reported Store Sales', 'Sunday Sales Deduction',
                'Comparable Sales (Mon–Sat)' if adjusted else 'Full-month Sales', 'Core Sales (Mon–Sat, No Vape)' if adjusted else 'Full-month Non-vape Sales'
            ]):
                _, previous, current = rows[idx]
                change = f'{(current-previous)/previous:+.2%} YoY' if previous and idx != 1 else None
                col.metric(label, safe_currency(current), change)
            st.caption('Comparable sales include vape. Core sales exclude vape separately, with Sunday vape added back to avoid double counting.' if adjusted else 'No Sunday deductions applied. Non-vape sales exclude full-month vape sales.')
        def row(name,a,b,share=False):
            return (name,a,b,b-a,None if share or not a else (b-a)/abs(a))
        names = ['Total store sales (reported)','Less: Sunday sales','Adjusted total (Mon–Sat, incl. vape)','Less: Vape sales (all month)','Add: Sunday vape overlap','Adjusted non-vape sales (Mon–Sat)']
        sections = [(f'{old} vs {new} Sales Comparison',['Description',old,new,'Variance ($)','Variance (%)'],[row(n,x,y) for n,x,y in zip(names,p,c)]),
            ('Performance Breakdown — Monday–Saturday',['Metric',old,new,'Variance ($)','Variance (%)'],[row('Non-vape sales (core proxy)',p[5],c[5]),row('Vape sales',-p[3]-p[4],-c[3]-c[4]),row('Total adjusted sales',p[2],c[2])])]
        if not adjusted:
            sections = [(f'{old} vs {new} Sales Comparison',['Description',old,new,'Variance ($)','Variance (%)'],[row('Total store sales (reported)',p[0],c[0]),row('Less: Vape sales (all month)',p[3],c[3]),row('Full-month non-vape sales',p[5],c[5])]),
                ('Performance Breakdown — Full Month',['Metric',old,new,'Variance ($)','Variance (%)'],[row('Non-vape sales (core proxy)',p[5],c[5]),row('Vape sales',-p[3],-c[3]),row('Total reported sales',p[0],c[0])])]
        for title,s in [(new,curr_s),(old,prev_s)]:
            if not s: continue
            rows = [(d.strftime('%m/%d/%Y'),-r['Gross'],r['Vape'],-r['Non-vape'],None) for d,r in s]
            rows.append(('Total Sunday adjustments',*[sum(r[i] for r in rows) for i in range(1,4)],None))
            sections.append((f'Breakdown of {title} Sunday Sales Removed',['Sunday date','Gross sales deducted','Vape added back','Net non-vape deducted',''],rows))
        sections.extend([('Vape vs. Non-Vape Sales Shift — Full Month',['Metric',old,new,'Variance','Change (%)'],[row(k,prev[k],curr[k]) for k in ('Gross','Vape','Non-vape')]+[row('Vape share of total sales',prev['Vape']/prev['Gross'] if prev['Gross'] else 0,curr['Vape']/curr['Gross'] if curr['Gross'] else 0,True)]),
            (f'{future} — Next-month Historical Reference',['Metric',old,future,'Variance ($)','Change (%)'],[row(k,prev[k],ref[k]) for k in ('Gross','Vape','Non-vape','Spirits / Liquors')])])
        # Shared financial tables: numeric Excel cells, readable web formatting.
        wb = openpyxl.Workbook(); ws = wb.active; ws.title = 'Monthly Sales'
        ws.sheet_view.showGridLines = False
        ws.freeze_panes = 'B3'
        money = '$#,##0.00;($#,##0.00);"—"'
        percent = '+0.00%;(0.00%);0.00%'
        for title, headers, rows in sections:
            st.subheader(title)
            def display(r):
                share = r[0] == 'Vape share of total sales'
                return [r[0]] + [('—' if v is None else (f'{v*100:+.2f} pts' if share and i==3 else f'{v:.2%}' if share or i==4 else f'(${abs(v):,.2f})' if v<0 else f'${v:,.2f}')) for i,v in enumerate(r[1:],1)]
            st.dataframe(pd.DataFrame([display(r) for r in rows],columns=headers),hide_index=True)
            ws.append([title]); rnum=ws.max_row
            ws.merge_cells(start_row=rnum,start_column=1,end_row=rnum,end_column=5)
            ws.row_dimensions[rnum].height=28
            ws.append(headers); ws.row_dimensions[ws.max_row].height=32
            for rn, color in [(rnum,'194863'),(rnum+1,'32749A')]:
                for cell in ws[rn]:
                    cell.fill=PatternFill('solid',fgColor=color)
                    cell.font=Font(name='Calibri',bold=True,color='FFFFFF',size=11)
                    cell.alignment=Alignment(vertical='center',wrap_text=True)
            for r in rows:
                ws.append(r); rn=ws.max_row
                share=r[0]=='Vape share of total sales'
                total=r[0].startswith(('Total','Adjusted','Non-vape sales (core'))
                ws.row_dimensions[rn].height=22
                for cell in ws[rn]:
                    cell.font=Font(name='Calibri',size=11,bold=total,color='17364A')
                    cell.fill=PatternFill('solid',fgColor='DCEAF3' if total else 'F3F7FA' if rn%2==0 else 'FFFFFF')
                    cell.alignment=Alignment(vertical='center',horizontal='left' if cell.column==1 else 'right')
                    cell.border=Border(bottom=Side(style='hair',color='D5E0E8'))
                    if cell.column>1: cell.number_format=percent if cell.column==5 else '0.00%' if share else money
                if share:
                    ws.cell(rn,4,r[3]*100).number_format='+0.00" pts";-0.00" pts";0.00" pts"'
                # Highlight performance, not mechanical deductions. Higher vape share is a risk.
                if (share or r[4] is not None) and not r[0].startswith(('Less:','Add:')) and r[3]!=0:
                    favorable = r[3]<0 if share else r[3]>0
                    cell=ws.cell(rn,4 if share else 5)
                    cell.fill=PatternFill('solid',fgColor='D9EAD3' if favorable else 'FCE0E0')
                    cell.font=Font(name='Calibri',bold=True,color='17643A' if favorable else 'A12626')
            ws.append([None])
        note='Non-vape sales are a core-business proxy, not exclusively alcohol. Historical sales are a reference, not a forecast.'
        st.caption(note)
        for text in [note, 'Apples-to-Apples: ON — prior-year Sundays assumed closed.' if adjusted else 'Apples-to-Apples: OFF — full-month reported sales.']:
            ws.append([text]); ws.merge_cells(start_row=ws.max_row,start_column=1,end_row=ws.max_row,end_column=5)
            ws.cell(ws.max_row,1).alignment=Alignment(wrap_text=True,vertical='center'); ws.row_dimensions[ws.max_row].height=30
        for col,width in zip('ABCDE',[49,25,25,25,20]): ws.column_dimensions[col].width=width
        ws.sheet_properties.pageSetUpPr.fitToPage=True
        ws.page_setup.orientation='landscape'; ws.page_setup.fitToWidth=1; ws.page_setup.fitToHeight=1
        ws.print_options.horizontalCentered=True
        ws.print_area=f'A1:E{ws.max_row}'
        buf=io.BytesIO(); wb.save(buf)
        st.download_button('Download Monthly Executive Report (.xlsx)',buf.getvalue(),f'{year}_{month:02d}_Monthly_Report.xlsx' if adjusted else f'{year}_{month:02d}_Monthly_Report_Unadjusted.xlsx')
    except Exception as exc:
        st.error(f'Monthly report could not be generated: {exc}')

# -------------------------------------------------------------
# Weekly KPI report: mirrors the Apps Script four-week PDF.
# CSV does not expose saved cell colors or document properties.
# Reconstruct colors using the script's rules and goal history.
# -------------------------------------------------------------
WEEKLY_COLORS = {'green':'#c6f6d5','yellow':'#fef3c7','red':'#fecaca'}

def weekly_number(value):
    import math
    s = str(value).strip().replace(',', '').replace('$', '')
    if s.startswith('(') and s.endswith(')'): s = '-' + s[1:-1]
    try:
        n = float(s.rstrip('%')) / (100 if s.endswith('%') else 1)
        return n if math.isfinite(n) else None
    except (ValueError, TypeError): return None

def weekly_key(s):
    return re.sub(r'\s+', ' ', re.sub(r'[0-9$.,]', '', str(s).replace('\xa0',' ')).strip()).lower()

@st.cache_data(ttl=300)
def weekly_auxiliary():
    from urllib.parse import quote
    result = []
    for name in ('_Metric Directions', '_Goal Log'):
        try:
            url = f'https://docs.google.com/spreadsheets/d/{SHEET_ID}/gviz/tq?tqx=out:csv&headers=1&sheet={quote(name)}'
            response = requests.get(url, timeout=15); response.raise_for_status()
            rows = list(csv.reader(io.StringIO(response.text)))
            if not rows or rows[0][0].strip().lower() != ('metric' if name == '_Metric Directions' else 'timestamp'):
                raise ValueError('Unexpected sheet response')
            result.append(rows[1:])
        except Exception: result.append(None)
    return result

def weekly_color(v,g,d):
    if v is None or g is None: return None
    if (v <= g if d == 'down' else v >= g): return WEEKLY_COLORS['green']
    return WEEKLY_COLORS['yellow'] if abs(v-g)/(g or 1) <= .05 else WEEKLY_COLORS['red']

def weekly_model(raw, selected=None, directions=None, logs=None):
    from zoneinfo import ZoneInfo
    rows = list(csv.reader(io.StringIO(raw)))
    idx = next(i for i,r in enumerate(rows) if r and r[0].strip() == 'Date')
    headers = [x.strip() for x in rows[idx]]
    goal = next((r for r in rows[:idx] if r and r[0].strip().lower() == 'goal'), None)
    if goal is None: raise ValueError('Goal row missing from CSV.')
    def val(r,i): return weekly_number(r[i]) if r and i<len(r) else None
    today = pd.Timestamp(datetime.now(ZoneInfo('America/New_York')).date())
    records = {}
    for r in rows[idx+1:]:
        if not r: continue
        d = pd.to_datetime(r[0], errors='coerce')
        if pd.notna(d) and d.normalize() <= today and any(weekly_number(x) not in (None,0) for x in r[1:32]): records[d.normalize()] = r
    dates = sorted(records, reverse=True)
    if selected is None: return dates
    window = [d for d in dates if d <= selected][:13]
    weeks = window[:4]
    dirs = {weekly_key(r[0]):r[1].strip().lower() for r in (directions or []) if len(r)>1}
    history = {}
    changes = []
    for r in logs or []:
        if len(r)<3: continue
        t = pd.to_datetime(r[0],errors='coerce'); g=weekly_number(r[2])
        if pd.isna(t): continue
        history.setdefault(weekly_key(r[1]),[]).append((t,g))
        if weeks[-1] <= t < selected+pd.Timedelta(days=1) and g is not None: changes.append((t,r[1],r[2]))
    def historical(i,k,d):
        eligible = sorted((x for x in history.get(k,[]) if x[0]<=d),key=lambda x:x[0],reverse=True)
        return eligible[0][1] if i!=1 and eligible and eligible[0][1] is not None else val(goal,i)
    def average(i,n):
        values=[val(records[d],i) for d in window[:n]]; values=[v for v in values if v is not None]
        return sum(values)/len(values) if values else None
    result=[]
    for i,h in enumerate(headers[1:],1):
        if i in (16,17,18,32) or not h: continue
        k=weekly_key(h); direction=dirs.get(k, 'down' if re.search('labor|cost|expense|shrink|loss|waste',k) else 'up')
        g=val(goal,i); values=[val(records[d],i) for d in weeks]; avgs=[average(i,4),average(i,13)]
        if all(v is None for v in [g,*values,*avgs]): continue
        rate='%' in h or 'percent' in k
        count=any(x in k for x in ('parcels','trans count','labor hours'))
        def fmt(v): return '' if v is None else f'{v:.2%}' if rate else f'{v:,.2f}' if count else f'${v:,.2f}'
        result.append(dict(key=k,metric=h,goal=fmt(g)+(' ↓' if direction=='down' else ' ↑'),values=[fmt(v) for v in values],avgs=[fmt(v) for v in avgs],colors=[weekly_color(v,historical(i,k,d),direction) for v,d in zip(values,weeks)],avgcolors=[weekly_color(v,g,direction) for v in avgs],marks=[False]*len(weeks),alert=g is not None and avgs[1] is not None and weekly_color(avgs[1],g,direction)==WEEKLY_COLORS['green'] and 'labor hours ot' not in k))
    lookup={r['key']:r for r in result}
    for j in range(len(weeks)):
        def green(k): return k in lookup and lookup[k]['colors'][j]==WEEKLY_COLORS['green']
        if green('total labor percent') and green('labor % for shipping') and (green('labor % for store') or green('labor % w/o lottery in store')):
            for r in result:
                if (r['key'] in ('total labor','shipping payroll','labor hours reg','labor hours ot','labor hours total') or r['key'].startswith('store payroll')) and r['colors'][j]!=WEEKLY_COLORS['green']:
                    r['colors'][j]=WEEKLY_COLORS['green']; r['marks'][j]=True
    notes=[f'{d:%b %d}: {records[d][32]}' for d in weeks if len(records[d])>32 and records[d][32].strip()]
    return weeks,result,notes,sorted(changes,key=lambda x:x[0],reverse=True)

WEEKLY_FOOTNOTE = '* Overwritten to Green because Total Labor Percent, Labor % For Shipping, and Store Labor % (or Store Labor % w/o Lottery) all met goal.'

def weekly_table(weeks,rows):
    headings=['Goal','Metric',*[d.strftime('%b %d %y') for d in weeks],'Avg 4 weeks','Avg 13 weeks']
    values=[]; fills=[]
    for r in rows:
        values.append([r['goal'],r['metric'],*[v+(' *' if m else '') for v,m in zip(r['values'],r['marks'])],*r['avgs']])
        fills.append([WEEKLY_COLORS['green'],'#fcfdff',*[c or ('#f6f9ff' if j%2==0 else '#fcfdff') for j,c in enumerate(r['colors'])],*[c or '#ffffff' for c in r['avgcolors']]])
    return headings,values,fills

def weekly_pdf(weeks,rows,sections,disclosure):
    from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer
    from reportlab.lib.pagesizes import landscape,letter
    from reportlab.lib.styles import getSampleStyleSheet
    from reportlab.lib import colors
    from xml.sax.saxutils import escape
    buf=io.BytesIO(); doc=SimpleDocTemplate(buf,pagesize=landscape(letter),leftMargin=18,rightMargin=18,topMargin=18,bottomMargin=18)
    styles=getSampleStyleSheet(); headings,values,fills=weekly_table(weeks,rows)
    # Match the original landscape snapshot: narrow white gutters between weeks.
    def spaced(line):
        return line[:2]+[x for v in line[2:2+len(weeks)] for x in (v,'')]+['']+line[-2:]
    widths=[91,166]+[47,14]*len(weeks)+[14,84,84]
    t=Table([spaced(headings)]+[spaced(v) for v in values],colWidths=widths,repeatRows=1,rowHeights=16.5,hAlign='LEFT')
    commands=[('FONTNAME',(0,0),(-1,0),'Helvetica-Bold'),('FONTSIZE',(0,0),(-1,-1),9),('LEFTPADDING',(0,0),(-1,-1),1),('RIGHTPADDING',(0,0),(-1,-1),1),('VALIGN',(0,0),(-1,-1),'MIDDLE'),('BACKGROUND',(0,0),(-1,0),colors.HexColor('#eef4ff')),('ALIGN',(0,0),(-1,-1),'CENTER'),('ALIGN',(1,1),(1,-1),'LEFT'),('FONTNAME',(0,1),(1,-1),'Helvetica-Bold'),('TOPPADDING',(0,0),(-1,-1),3),('BOTTOMPADDING',(0,0),(-1,-1),3)]
    for i,line in enumerate(fills,1):
        for j,c in enumerate(line):
            col=j if j<2 else 2+2*(j-2) if j<2+len(weeks) else len(widths)-len(line)+j
            commands.append(('BACKGROUND',(col,i),(col,i),colors.HexColor(c)))
        for j,m in enumerate(rows[i-1]['marks'],2):
            if m: commands.append(('FONTNAME',(2+2*(j-2),i),(2+2*(j-2),i),'Helvetica-Oblique'))
    t.setStyle(TableStyle(commands)); story=[t,Spacer(1,8)]
    for title,items in sections:
        if items:
            story.append(Paragraph(escape(title),styles['Heading3']))
            story.extend(Paragraph(escape(str(item)),styles['BodyText']) for item in items)
    if any(any(r['marks']) for r in rows):
        story.extend([Spacer(1,6),Paragraph(escape(WEEKLY_FOOTNOTE),styles['Italic'])])
    story.append(Paragraph(escape(disclosure),styles['BodyText']))
    doc.build(story)
    return buf.getvalue()

def render_weekly_report(raw):
    import html
    st.subheader('Weekly KPI Report')
    try:
        dates=weekly_model(raw)
        if not dates: raise ValueError('No completed weekly records found.')
        left,right=st.columns(2)
        year=left.selectbox('Year',sorted({d.year for d in dates},reverse=True))
        selected=right.selectbox('Week ending',[d for d in dates if d.year==year],format_func=lambda d:d.strftime('%B %d, %Y'))
        dirs,logs=weekly_auxiliary()
        weeks,rows,notes,changes=weekly_model(raw,selected,dirs,logs)
    except (ValueError,StopIteration) as exc:
        st.error(f'Weekly data could not be loaded: {exc}'); return
    checks = [(dirs is not None, 'Metric directions available' if dirs is not None else 'Metric directions unavailable; defaults used'), (logs is not None, 'Goal history available' if logs is not None else 'Goal history unavailable; current goals used')]
    checks.append((len(weeks) == 4, f'{len(weeks)} of 4 reporting weeks available'))
    show_data_health(checks, 'Weekly report health')
    disclosure='Colors reconstructed from CSV using Apps Script defaults and available historical goals; saved sheet colors and override notes are not accessible.'
    if dirs is None: disclosure+=' Metric directions unavailable; script defaults used.'
    if logs is None: disclosure+=' Goal log unavailable; current goals used.'
    # Overview and PDF share the same weekly model and override markers.
    # Fixed KPI identities define the layout only; all results come from weekly_model.
    groups = [
        ('Sales performance', [('weekly inside sales w/o lottery','Inside Sales w/o Lottery'), ('vape sales','Vape Sales'), ('avg ticket order inside','Avg. Inside Ticket')]),
        ('Labor & efficiency', [('total labor','Total Labor'), ('labor hours total','Labor Hours Total'), ('total labor percent','Total Labor Percent'), ('labor / store transaction','Labor / Store Transaction')])
    ]
    lookup = {r['key']: r for r in rows}
    priority = [k for _, group in groups for k, _ in group]
    cards = [lookup[k] for k in priority if k in lookup]
    green = WEEKLY_COLORS['green']
    def evaluated(r):
        return bool(r and r['values'][0] and r['colors'][0])
    def passed(r):
        return evaluated(r) and r['colors'][0] == green
    achieved = sum(bool(passed(lookup.get(k))) for k in priority)
    overridden = sum(bool(passed(r) and r['marks'][0]) for r in cards)
    unavailable = sum(not evaluated(lookup.get(k)) for k in priority)
    total = len(priority)
    segments = ''.join(f'<span style="flex:1;height:8px;border-radius:4px;background:{lookup[k]["colors"][0] if evaluated(lookup.get(k)) else "#d1d5db"}"></span>' for k in priority)
    st.markdown(f'<div style="border:1px solid rgba(128,128,128,.3);border-radius:10px;padding:14px 18px"><div style="display:flex;justify-content:space-between;align-items:center"><div><small>Priority KPI achievement</small><div style="font-size:26px;font-weight:700">{achieved} / {total} goals met</div></div><strong style="font-size:26px">{achieved/total:.0%}</strong></div><div style="display:flex;gap:5px;margin:10px 0">{segments}</div><small>{achieved-overridden} directly achieved · {overridden} labor overrides{f" · {unavailable} unavailable" if unavailable else ""}</small></div>', unsafe_allow_html=True)
    for heading, group in groups:
        st.subheader(heading)
        cols = st.columns(len(group) if len(group)==3 else 2)
        for i,(key,label) in enumerate(group):
            r = lookup.get(key)
            col = cols[i % len(cols)]
            if not r:
                col.caption(f'{label}: unavailable')
                continue
            color = r['colors'][0] if evaluated(r) else '#e5e7eb'
            value = r['values'][0] or '—'
            cur = weekly_number(value)
            prev = weekly_number(r['values'][1]) if len(weeks)>1 else None
            marker = ' *' if r['marks'][0] and cur is not None else ''
            change = 'WoW unavailable'
            if cur is not None and prev is not None:
                if '%' in r['metric'] or 'percent' in key:
                    change = f'{(cur-prev)*100:+.2f} pp WoW'
                elif prev != 0:
                    change = f'{(cur-prev)/abs(prev):+.2%} WoW'
            detail = 'Labor override applied · ' + change if marker else change
            ink = {green:'#166534', WEEKLY_COLORS['yellow']:'#854d0e', WEEKLY_COLORS['red']:'#991b1b'}.get(color,'#374151')
            col.markdown(f'<div style="border:1px solid rgba(128,128,128,.3);border-radius:9px;padding:12px 15px;margin-bottom:8px"><small>{html.escape(label)}</small><div style="font-size:25px;font-weight:700;margin:3px 0 5px">{html.escape(value+marker)}</div><small>Goal: {html.escape(r["goal"])}</small><div style="background:{color};color:{ink};border-radius:5px;padding:4px 8px;margin-top:7px;font-size:12px;font-weight:500">{html.escape(detail)}</div></div>',unsafe_allow_html=True)
    if unavailable:
        st.caption('Unavailable KPIs are not counted as achieved.')
    if cards:
        st.subheader('Performance trends')
        metric=st.selectbox('Metric',[r['metric'] for r in cards])
        r=next(r for r in cards if r['metric']==metric)
        trend=pd.DataFrame({'Week':list(reversed(weeks)), 'Actual':[weekly_number(v) for v in reversed(r['values'])], 'Current goal':weekly_number(r['goal'].rstrip(' ↑↓'))}).set_index('Week')
        st.line_chart(trend)
    headings,values,fills=weekly_table(weeks,rows)
    table='<div style="overflow-x:auto"><table style="border-collapse:collapse;width:100%;font-size:12px;color:#202020"><thead><tr>'+''.join(f'<th style="background:#eef4ff;padding:7px">{html.escape(h)}</th>' for h in headings)+'</tr></thead><tbody>'
    for i,line in enumerate(values):
        table+='<tr>'
        for j,v in enumerate(line):
            italic='font-style:italic;' if 2<=j<2+len(weeks) and rows[i]['marks'][j-2] else ''
            table+=f'<td style="background:{fills[i][j]};padding:6px;border:1px solid #fff;text-align:{"left" if j==1 else "center"};{italic}{"font-weight:bold;" if j<2 else ""}">{html.escape(v)}</td>'
        table+='</tr>'
    with st.expander('Full weekly KPI table'):
        st.markdown(table+'</tbody></table></div>',unsafe_allow_html=True)
        st.caption(disclosure)
    sections=[('Goals Ready to Update',[f"{r['metric']}: 13w Avg is {r['avgs'][1]} (Goal: {r['goal']})" for r in rows if r['alert']]),('Notes',notes),('Recent Goal Updates',[f'[{t:%b %d}] {m} → {v}' for t,m,v in changes])]
    for title,items in sections:
        if items:
            st.subheader(title)
            for item in items: st.text(item)
    if any(any(r['marks']) for r in rows):
        st.caption(WEEKLY_FOOTNOTE)
    try:
        pdf=weekly_pdf(weeks,rows,sections,disclosure)
        st.download_button('Download Weekly KPI Report (PDF)',pdf,f'Weekly KPIs - Week Ending {selected:%b %d %Y}.pdf',mime='application/pdf')
    except ImportError: st.error('Add reportlab to requirements.txt to enable PDF downloads.')

# -------------------------------------------------------------
# Data Health and read-only report archive (no financial mutations).
# -------------------------------------------------------------
from pathlib import Path

APP_ROOT = Path(__file__).resolve().parent


def show_data_health(checks, label="Data Health"):
    issues = sum(not ok for ok, _ in checks)
    with st.sidebar.expander(f"{label} · {issues} issue(s)" if issues else f"{label} · Checks passed", expanded=False):
        for ok, message in checks:
            if ok:
                st.caption("✓ " + message)
            else:
                st.warning(message)


def validate_kpi_records(frame, required, check_gaps=True):
    checks = [(not frame.empty, "Weekly records available"),
              (not frame['Date'].dt.normalize().duplicated().any(), "No duplicate weekly dates" if not frame['Date'].dt.normalize().duplicated().any() else "Duplicate weekly dates detected")]
    dates = frame['Date'].dt.normalize().drop_duplicates().sort_values()
    if check_gaps and len(dates) > 1:
        gaps = int((dates.diff().dt.days.dropna() != 7).sum())
        checks.append((gaps == 0, "Weekly date spacing verified" if not gaps else f"{gaps} irregular weekly date interval(s)"))
    normalize = lambda x: re.sub(r'[^a-zA-Z0-9]', '', str(x)).lower()
    for label, aliases in required.items():
        col = next((c for a in aliases for c in frame.columns if normalize(c) == normalize(a)), None)
        if col is None:
            checks.append((False, f"Missing column: {label}"))
        else:
            missing = int(frame[col].apply(weekly_number).isna().sum())
            checks.append((missing == 0, f"{label}: {missing} missing or invalid value(s)" if missing else f"{label}: numeric values available"))
    return checks


def first_archive_file(paths):
    return next((p for p in paths if p.is_file()), None)


def render_report_archive():
    st.subheader("Report Archive")
    st.caption("Previously saved reports and supporting POS documents")
    root = APP_ROOT / 'report_archive'
    kind = st.segmented_control('Report type', ['All', 'Weekly', 'Monthly', 'Quarterly', 'Annual'], default='All', key='archive_kind') or 'All'
    entries = {}

    def add(category, year, role, path, relative_name=None):
        if not path.is_file() or path.is_symlink() or path.suffix.lower() not in {'.pdf', '.xlsx'}:
            return
        if not path.resolve().is_relative_to(APP_ROOT.resolve()):
            return
        if kind != 'All' and category != kind.lower():
            return
        # Canonical paths are scanned last and replace legacy copies.
        key = (category, str(year), role, relative_name or path.name.lower())
        entries[key] = path

    # Legacy source documents and previously saved flat report folders.
    for folder in [APP_ROOT, APP_ROOT/'pdf_archive', APP_ROOT/'sundays']:
        for path in folder.glob('*.pdf'):
            match = re.fullmatch(r'(\d{4})_(Q[1-4])', path.stem, re.I)
            if match:
                add('quarterly', match[1], 'source', path, path.name.lower())
    for folder in (APP_ROOT/'monthly_archive').glob('*'):
        if folder.is_dir() and folder.name.isdigit():
            for path in folder.glob('*.pdf'):
                add('monthly', folder.name, 'source', path)
            for path in (folder/'sundays').glob('*.pdf'):
                add('monthly', folder.name, 'source', path, 'sundays/'+path.name.lower())
    for category in ['annual', 'quarterly', 'monthly', 'weekly']:
        for folder in (root/category).glob('*'):
            if not folder.is_dir() or not folder.name.isdigit():
                continue
            for path in folder.glob('*'):
                add(category, folder.name, 'reports', path)
            for role in ['source', 'reports']:
                base = folder/role
                for path in base.rglob('*'):
                    add(category, folder.name, role, path, path.relative_to(base).as_posix().lower())

    years = sorted({key[1] for key in entries}, reverse=True)
    selected = st.selectbox('Year', ['All'] + years, key='archive_year')
    def display(role):
        rows = [(key,path) for key,path in entries.items() if key[2]==role and (selected=='All' or key[1]==selected)]
        if not rows:
            st.caption('No saved reports for this selection.' if role=='reports' else 'No supporting documents for this selection.')
        for key,path in sorted(rows, key=lambda item:(item[0][1],item[1].name), reverse=True):
            with st.container(border=True):
                left,right=st.columns([4,1])
                left.write(path.stem)
                left.caption(f'{key[0].title()} · {key[1]} · {path.suffix[1:].upper()}')
                right.download_button('Download', path.read_bytes(), file_name=path.name, mime='application/pdf' if path.suffix.lower()=='.pdf' else 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', key='archive_'+repr(key))
    st.markdown('**Generated Reports**')
    display('reports')
    with st.expander('Supporting Source Documents', expanded=False):
        display('source')
    with st.expander('Archive instructions', expanded=False):
        st.caption('Save approved reports under report_archive/<type>/<year>/reports/. Store original POS PDFs under source/ (monthly Sunday PDFs under source/sundays/). Legacy folders remain readable during migration. Use private, access-controlled storage only. Downloads do not automatically save snapshots.')

# -------------------------------------------------------------
# Annual reporting: matched Sunday-ending weeks, no duplicate source storage.
# -------------------------------------------------------------
def annual_model(frame, year, normalize_sales, today):
    norm=lambda x: re.sub(r'[^a-zA-Z0-9]', '', str(x)).lower()
    def series(f, aliases, prefix=None):
        col=next((c for a in aliases for c in f.columns if norm(c)==norm(a)),None)
        if col is None and prefix:
            matches=[c for c in f.columns if norm(c).startswith(prefix)]
            if len(matches)==1: col=matches[0]
        return f[col].map(weekly_number).astype(float) if col is not None else pd.Series(float('nan'),index=f.index)
    def fields(f):
        inside=series(f,['Weekly Inside sales w/o lottery','INSIDE SALES'])
        shipping=series(f,['Total Shipping Sales'])
        labor=series(f,['Total Labor Under','Total Labor'])
        store=series(f,['Store Payroll 100hrs $2100','Store Payroll 110hrs','Store Payroll 110hrs $2310'], 'storepayroll')
        fallback=store+series(f,['Shipping Payroll'])
        labor=labor.where(labor.notna() & (labor!=0),fallback.combine_first(labor))
        return pd.DataFrame(dict(inside=inside,shipping=shipping,gross=inside+shipping,labor=labor,vape=series(f,['VAPE SALES']),hours=series(f,['Labor Hours Total'])),index=f.index)
    def metrics(f):
        values=fields(f)
        return {k:float(v.sum()) if len(v) and v.notna().all() else None for k,v in values.items()}
    f=frame.copy(); f['Date']=f['Date'].dt.normalize()
    f=f[f.Date<=today]
    activity=fields(f)[['inside','shipping','labor','vape','hours']]
    f=f[activity.fillna(0).ne(0).any(axis=1)]
    result=[]; checks=[]
    for q in range(1,5):
        def select(y):
            start=pd.Timestamp(y,3*q-2,1); end=start+pd.DateOffset(months=3)
            expected=pd.date_range(start,end-pd.Timedelta(days=1),freq='W-SUN')
            part=f[(f.Date>=start)&(f.Date<end)].copy()
            return part,expected
        a,ea=select(year); b,eb=select(year-1)
        if ea.empty or ea[0]>today: continue
        # Compare the same ordinal Sunday slots within each quarter.
        n=min(len(ea[ea<=today]),len(eb))
        da,db=ea[:n],eb[:n]
        a=a[a.Date.isin(da)]; b=b[b.Date.isin(db)]
        complete=(len(a)==len(b)==n and not a.Date.duplicated().any() and not b.Date.duplicated().any())
        checks.append((complete,f'Q{q}: {len(a)} current / {len(b)} prior / {n} expected weeks'))
        x,y=metrics(a),metrics(b)
        # Match actual available slots; never compare an unmatched week or duplicate.
        valid_a=set(a.Date)-set(a.loc[a.Date.duplicated(keep=False),'Date'])
        valid_b=set(b.Date)-set(b.loc[b.Date.duplicated(keep=False),'Date'])
        pairs=[(d,e) for d,e in zip(da,db) if d in valid_a and e in valid_b]
        da=[d for d,e in pairs]; db=[e for d,e in pairs]
        a=a[a.Date.isin(da)]; b=b[b.Date.isin(db)]
        x,y=metrics(a),metrics(b)
        for label,part in [(year,a),(year-1,b)]:
            for key,values in fields(part).items():
                if key=='gross': continue
                missing=int(values.isna().sum())
                checks.append((bool(len(values)) and missing==0,f'Q{q} {label}: {key} — {missing} missing/invalid of {len(values)} matched weeks'))
        x['adjusted'],y['adjusted']=x['inside'],y['inside']
        adjusted_ok=bool(pairs)
        if normalize_sales and year==2026:
            path=first_archive_file([APP_ROOT/'report_archive'/'quarterly'/str(year)/'source'/f'{year}_Q{q}.pdf',APP_ROOT/'report_archive'/'quarterly'/str(year)/'source'/f'{year}_q{q}.pdf',APP_ROOT/'pdf_archive'/f'{year}_Q{q}.pdf',APP_ROOT/'sundays'/f'{year}_Q{q}.pdf',APP_ROOT/f'{year}_Q{q}.pdf',APP_ROOT/f'{year}_q{q}.pdf',APP_ROOT/'pdf_archive'/f'{year}_q{q}.pdf'])
            try:
                sun=parse_sundays_from_pdf_bytes(path.read_bytes()) if path else pd.DataFrame()
                if not sun.empty:
                    sun['Date']=pd.to_datetime(sun.Date).dt.normalize(); sun=sun[sun.Date.isin(da)]
                adjusted_ok=bool(pairs) and not sun.empty and set(sun.Date)==set(da) and (sun.Gross_Total>=sun.Vape_Sales).all() and (sun.Vape_Sales>=0).all()
                if adjusted_ok and x['inside'] is not None and y['inside'] is not None:
                    if q<=2 and x['vape'] is not None and y['vape'] is not None:
                        x['adjusted']=x['inside']-x['vape']-float(sun.Net_Alcohol.sum()); y['adjusted']=y['inside']-y['vape']
                    elif q>2: x['adjusted']=x['inside']-float(sun.Gross_Total.sum())
                    else: adjusted_ok=False
                else: adjusted_ok=False
            except Exception: adjusted_ok=False
            if not adjusted_ok: x['adjusted']=y['adjusted']=None
            checks.append((adjusted_ok,f'Q{q}: Sunday adjustment coverage'))
        for m in (x,y): m['rate']=m['labor']/m['gross'] if m['labor'] is not None and m['gross'] else None
        # Bonus thresholds are identical to existing quarterly engine; only full 13-week quarters qualify for this summary.
        bonus=None
        if complete and adjusted_ok and n==13 and len(ea)==len(eb)==13 and x['adjusted'] is not None and y['adjusted'] and x['rate'] is not None and x['labor']>0:
            growth=(x['adjusted']/y['adjusted']-1)*100
            bonus=next((v for t,v in [(25,2500),(20,2000),(15,1500),(8,1000),(6,750),(4,500)] if growth>=t),0)+next((v for t,v in [(8,1000),(9,750),(11,500)] if x['rate']*100<=t),0)
        result.append((f'Q{q}',x,y,bonus,len(pairs)))
    return result,checks


def render_annual_report(frame):
    from zoneinfo import ZoneInfo
    today=pd.Timestamp(datetime.now(ZoneInfo('America/New_York')).date())
    st.subheader('Annual Business Performance Review')
    years=sorted({int(y) for y in frame.Date.dt.year if y<=today.year},reverse=True)
    if not years: st.info('No annual records available.'); return
    left,right=st.columns(2)
    year=left.selectbox('Reporting year',years,key='annual_year')
    adjusted=right.toggle('Apples-to-Apples',value=year==2026,disabled=year!=2026,key='annual_adjust') and year==2026
    st.caption(f'{year} vs {year-1} · matched Sunday-ending reporting weeks · through {today:%b %d, %Y}' if year==today.year else f'{year} vs {year-1} · matched Sunday-ending reporting weeks')
    rows,checks=annual_model(frame,year,adjusted,today)
    show_data_health(checks,'Annual data health')
    if not rows: st.info('No comparable periods available.'); return
    if any(not ok for ok,_ in checks): st.caption('Results use matched available reporting weeks. Some metrics or adjustments may be unavailable; see Data Health.')
    def total(side,key):
        vals=[r[side][key] for r in rows if r[4]>0]
        if not vals: return None
        return sum(vals) if all(v is not None for v in vals) else None
    def rate(side):
        g,l=total(side,'gross'),total(side,'labor')
        return l/g if g and l is not None else None
    def fmt(v,pct=False): return 'Unavailable' if v is None else f'{v:.2%}' if pct else f'${v:,.2f}'
    def delta(a,b,pct=False): return None if a is None or b is None or (not pct and not b) else f'{(a-b)*100:+.2f} pp' if pct else f'{a/b-1:+.2%} YoY'
    cols=st.columns(4)
    for c,(label,key) in zip(cols,[('Total Business Revenue','gross'),('Comparable Store Sales' if adjusted else 'Reported Store Sales','adjusted'),('Total Labor Cost','labor'),('Labor Cost as % of Revenue','rate')]):
        a,b=(rate(1),rate(2)) if key=='rate' else (total(1,key),total(2,key))
        c.metric(label,fmt(a,key=='rate'),delta(a,b,key=='rate'),delta_color='inverse' if key in ('labor','rate') else 'normal')
    st.caption('Revenue = inside sales excluding lottery + shipping. Labor cost is not total operating expense. Figures cover matched reporting weeks only.')
    cy,py=str(year),str(year-1)
    options={'Total Business Revenue':'gross','Reported Store Sales':'inside','Shipping Revenue':'shipping','Labor Cost':'labor'}
    st.markdown('#### Business Performance by Quarter')
    choice=st.selectbox('Performance measure',list(options),key='annual_performance_measure')
    k=options[choice]
    table=pd.DataFrame([{'Quarter':q,cy:x[k],py:y[k],'YoY':x[k]/y[k]-1 if x[k] is not None and y[k] else None,'Matched weeks':n} for q,x,y,_,n in rows])
    if table[[cy,py]].notna().any().any():
        # Group years side by side instead of stacking their revenue.
        import altair as alt
        chart_data = table.melt(id_vars=['Quarter'], value_vars=[cy, py],
                                var_name='Year', value_name='Amount').dropna(subset=['Amount'])
        chart = alt.Chart(chart_data).mark_bar(cornerRadiusTopLeft=3, cornerRadiusTopRight=3).encode(
            x=alt.X('Quarter:N', sort=['Q1','Q2','Q3','Q4'], title=None,
                    axis=alt.Axis(labelAngle=0, labelPadding=10)),
            xOffset=alt.XOffset('Year:N', sort=[cy, py]),
            y=alt.Y('Amount:Q', title=None, axis=alt.Axis(format='$.3~s', tickCount=5)),
            color=alt.Color('Year:N', scale=alt.Scale(domain=[cy, py], range=['#4f46e5','#94a3b8']),
                            legend=alt.Legend(title=None, orient='top', direction='horizontal', symbolType='circle')),
            tooltip=[alt.Tooltip('Quarter:N'), alt.Tooltip('Year:N'),
                     alt.Tooltip('Amount:Q', title=choice, format='$,.2f')]
        ).properties(height=320)
        st.altair_chart(chart, use_container_width=True)
    st.dataframe(table.style.format({cy:'${:,.2f}',py:'${:,.2f}','YoY':'{:+.2%}'},na_rep='—'),hide_index=True)
    # Revenue components are mutually exclusive; vape is a subset of store sales.
    def nonvape(side):
        i,v=total(side,'inside'),total(side,'vape')
        return i-v if i is not None and v is not None and 0<=v<=i else None
    revenue=pd.DataFrame([{'Revenue source':label,cy:a,py:b,'Current share':a/total(1,'gross') if a is not None and total(1,'gross') else None,'Prior share':b/total(2,'gross') if b is not None and total(2,'gross') else None} for label,a,b in [('Non-vape store sales',nonvape(1),nonvape(2)),('Vape sales',total(1,'vape'),total(2,'vape')),('Shipping revenue',total(1,'shipping'),total(2,'shipping'))]])
    details=pd.DataFrame([{'Metric':label,cy:a,py:b,'Change':(a-b) if a is not None and b is not None else None,'YoY':a/b-1 if a is not None and b else None,'Unit':unit} for label,a,b,unit in [('Total business revenue',total(1,'gross'),total(2,'gross'),'USD'),('Reported store sales',total(1,'inside'),total(2,'inside'),'USD'),('Comparable store sales',total(1,'adjusted'),total(2,'adjusted'),'USD'),('Shipping revenue',total(1,'shipping'),total(2,'shipping'),'USD'),('Vape sales',total(1,'vape'),total(2,'vape'),'USD'),('Total labor cost',total(1,'labor'),total(2,'labor'),'USD'),('Labor hours',total(1,'hours'),total(2,'hours'),'Hours'),('Labor cost as % of revenue',rate(1),rate(2),'Rate')]])
    with st.expander('Revenue Mix & Business Growth'):
        st.dataframe(revenue.style.format({cy:'${:,.2f}',py:'${:,.2f}','Current share':'{:.2%}','Prior share':'{:.2%}'},na_rep='—'),hide_index=True)
        st.caption('Reported revenue mix before comparison adjustments. Non-vape sales are not necessarily exclusively alcohol.')
    with st.expander('Financial Performance & Labor Efficiency'):
        display=details.copy().astype(object)
        for idx,r in details.iterrows():
            for col in [cy,py,'Change','YoY']:
                v=r[col]
                display.loc[idx,col]='—' if pd.isna(v) else (f'{v:+.2%}' if col=='YoY' else f'{v*100:+.2f} pp' if r.Unit=='Rate' and col=='Change' else f'{v:.2%}' if r.Unit=='Rate' else f'{v:,.2f}' if r.Unit=='Hours' else f'${v:,.2f}')
        st.dataframe(display.drop(columns='Unit'),hide_index=True)
    bonuses=pd.DataFrame([{'Quarter':q,'Calculated bonus':b,'Status':'Not finalized / unavailable' if b is None else 'Calculated — not confirmed payout'} for q,_,_,b,_ in rows])
    with st.expander('Quarterly Bonus Qualification'):
        st.dataframe(bonuses.style.format({'Calculated bonus':'${:,.2f}'},na_rep='—'),hide_index=True)
        st.caption('Calculated amounts only, not confirmed payouts. Incomplete or non-13-week quarters are excluded.')
    # Export a stable executive report independent of the chart selection.
    quarterly=pd.DataFrame([{'Quarter':q,cy:x['gross'],py:y['gross'],'YoY':x['gross']/y['gross']-1 if x['gross'] is not None and y['gross'] else None,'Matched weeks':n} for q,x,y,_,n in rows])
    buf=io.BytesIO()
    with pd.ExcelWriter(buf,engine='openpyxl') as writer:
        for name,data in [('Executive Overview',details.drop(columns='Unit')),('Quarterly Revenue',quarterly),('Revenue Mix',revenue),('Bonus Qualification',bonuses),('Data Health',pd.DataFrame(checks,columns=['Passed','Check']))]:
            data.to_excel(writer,sheet_name=name,index=False)
            ws=writer.sheets[name]; ws.freeze_panes='B2'; ws.sheet_view.showGridLines=False
            for cell in ws[1]: cell.fill=PatternFill('solid',fgColor='194863'); cell.font=Font(bold=True,color='FFFFFF')
            for cells in ws.iter_rows(min_row=2):
                for cell in cells:
                    cell.fill=PatternFill('solid',fgColor='F3F7FA' if cell.row%2==0 else 'FFFFFF')
                if name=='Executive Overview':
                    unit=details.iloc[cells[0].row-2]['Unit']
                    for cell in cells[1:4]: cell.number_format='0.00%' if unit=='Rate' else '#,##0.00' if unit=='Hours' else '$#,##0.00;($#,##0.00)'
                    cells[4].number_format='+0.00%;-0.00%;0.00%'
                elif name in ('Quarterly Revenue','Revenue Mix'):
                    cells[1].number_format=cells[2].number_format='$#,##0.00'; cells[3].number_format='0.00%'
                    if name=='Revenue Mix': cells[4].number_format='0.00%'
                elif name=='Bonus Qualification': cells[1].number_format='$#,##0.00'
                if name in ('Executive Overview','Quarterly Revenue'):
                    cell=cells[4] if name=='Executive Overview' else cells[3]
                    if isinstance(cell.value,(int,float)) and cell.value!=0:
                        lower=name=='Executive Overview' and cells[0].value in ('Total labor cost','Labor hours','Labor cost as % of revenue')
                        cell.font=Font(bold=True,color='17643A' if (cell.value<0 if lower else cell.value>0) else 'A12626')
            for col in ws.columns: ws.column_dimensions[get_column_letter(col[0].column)].width=min(75,max(22,max(len(str(c.value or '')) for c in col)+3))
        writer.sheets['Executive Overview'].append(['Comparison adjustments','ON' if adjusted else 'OFF'])
        writer.sheets['Executive Overview'].append(['Scope','Matched reporting weeks; not a profit and loss statement.'])
    st.download_button('Download Annual Business Performance Report (.xlsx)',buf.getvalue(),f'{year}_Annual_Business_Performance.xlsx',mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')


# Monthly mode runs independently of the weekly Google Sheet connection.
st.markdown("""
<div class="header-box">
    <div style="font-size:12px;color:#c7d2fe;letter-spacing:1px;">LIQUORS VENTURES, LLC</div>
    <div style="font-size:28px;font-weight:700;line-height:1.4;">Executive Analytics</div>
    <div style="font-size:13px;color:#e0e7ff;">Financial Performance &amp; Operational Reporting</div>
</div>
""", unsafe_allow_html=True)
report_mode = st.segmented_control(
    "Reporting Period", ["Weekly", "Monthly", "Quarterly", "Annual", "Archive"],
    default="Quarterly", selection_mode="single", key="reporting_period"
) or "Quarterly"
if report_mode == 'Archive':
    render_report_archive()
    st.stop()

if report_mode == 'Monthly':
    st.sidebar.caption('Data source: POS PDFs (archive or manual upload)')
    render_monthly_report()
    st.stop()

st.sidebar.header("Data Settings")
if st.sidebar.button("Refresh Data", key="refresh_kpis"):
    fetch_online_kpis.clear()
    weekly_auxiliary.clear()
csv_text, err_msg, fetched_at = fetch_online_kpis()
source_name = "Google Sheets"
df_kpi = None

if csv_text:
    df_kpi, parse_err = parse_kpi_text(csv_text)
    if parse_err:
        st.sidebar.warning(parse_err)

manual_kpi = st.sidebar.file_uploader("Upload Weekly KPIs CSV (Backup)", type=["csv"])
if manual_kpi is not None:
    manual_text = manual_kpi.getvalue().decode('utf-8', errors='ignore')
    df_manual, manual_err = parse_kpi_text(manual_text)
    if df_manual is not None:
        df_kpi = df_manual
        csv_text = manual_text
        source_name = "Uploaded backup CSV"
        st.sidebar.success("Loaded Weekly KPIs from uploaded file!")

if df_kpi is not None:
    st.sidebar.caption(f"Data source: {source_name}")
    if source_name == "Google Sheets" and fetched_at:
        st.sidebar.caption(f"Last retrieved: {fetched_at}")
    else:
        st.sidebar.caption("Backup CSV active; refresh does not replace the uploaded file.")
else:
    st.sidebar.warning("No usable KPI source")

if df_kpi is None or df_kpi.empty:
    st.error("Cannot access Google Sheet. Please check link permissions or upload a backup CSV.")
    st.stop()

if report_mode == 'Annual':
    render_annual_report(df_kpi)
    st.stop()

if report_mode == 'Weekly':
    show_data_health(validate_kpi_records(df_kpi[df_kpi['Date'] <= pd.Timestamp.today().normalize()], {}, check_gaps=False), "KPI source health")
    render_weekly_report(csv_text)
    st.stop()

# Helper function to find and sum columns safely
def get_col_sum(df, possible_names):
    norm_targets = [re.sub(r'[^a-zA-Z0-9]', '', n).lower() for n in possible_names]
    for target in norm_targets:
        for col in df.columns:
            c_norm = re.sub(r'[^a-zA-Z0-9]', '', str(col)).lower()
            if c_norm == target:
                return float(df[col].apply(clean_numeric_val).sum())
    return 0.0

# -------------------------------------------------------------
# 3. Header Controls
# -------------------------------------------------------------
with st.container(border=True):
    st.markdown("**Reporting filters**")
    c1, c2, c3 = st.columns([1, 2, 1])
    with c1:
        year = st.selectbox("Year", sorted(df_kpi['Date'].dt.year.unique(), reverse=True), index=0)
    with c2:
        quarter = st.segmented_control("Quarter", ["Q1", "Q2", "Q3", "Q4"], default="Q3", selection_mode="single", key="reporting_quarter") or "Q3"
    with c3:
        apples_to_apples = st.toggle("Apples-to-Apples", value=True)
    st.caption(f"{quarter} {year} · Comparing with {quarter} {year-1}")

# -------------------------------------------------------------
# 4. Permanent Archive Loader + Sidebar Fallback
# -------------------------------------------------------------
st.sidebar.header("Quarterly POS PDF")
uploaded_pdf = st.sidebar.file_uploader(
    f"Upload custom {year} {quarter} Daily POS PDF", 
    type=["pdf"]
)

df_sundays = pd.DataFrame()

# Prefer the centralized archive, retaining the original fallback order.
possible_pdf_paths = [
    APP_ROOT / 'report_archive' / 'quarterly' / str(year) / 'source' / f'{year}_{quarter}.pdf',
    APP_ROOT / 'report_archive' / 'quarterly' / str(year) / 'source' / f'{year}_{quarter.lower()}.pdf',
    APP_ROOT / f'pdf_archive/{year}_{quarter}.pdf',
    APP_ROOT / f'sundays/{year}_{quarter}.pdf',
    APP_ROOT / f'{year}_{quarter}.pdf',
    APP_ROOT / f'{year}_{quarter.lower()}.pdf',
    APP_ROOT / f'pdf_archive/{year}_{quarter.lower()}.pdf'
]
found_archived_file = first_archive_file(possible_pdf_paths)

if uploaded_pdf is not None:
    with st.spinner(f"Parsing uploaded {quarter} PDF..."):
        df_sundays = parse_sundays_from_pdf_bytes(uploaded_pdf.getvalue())
        st.sidebar.success(f"Loaded from upload: {len(df_sundays)} Sundays found!")
elif found_archived_file is not None:
    with open(found_archived_file, "rb") as f:
        file_bytes = f.read()
    df_sundays = parse_sundays_from_pdf_bytes(file_bytes)
    st.sidebar.info(f"Auto-loaded archive: {found_archived_file.name} ({len(df_sundays)} Sundays)")

sunday_gross = df_sundays['Gross_Total'].sum() if not df_sundays.empty else 0.0
sunday_vape = df_sundays['Vape_Sales'].sum() if not df_sundays.empty else 0.0
sunday_net_deduction = df_sundays['Net_Alcohol'].sum() if not df_sundays.empty else 0.0

# -------------------------------------------------------------
# 5. Quarter Aggregation (13-Week Blocks)
# -------------------------------------------------------------
quarter_map = {"Q1": (1, 3), "Q2": (4, 6), "Q3": (7, 9), "Q4": (10, 12)}
start_m, end_m = quarter_map[quarter]

# Preserve the original quarterly aggregation and POS deduction logic.
df_curr = df_kpi[(df_kpi['Date'].dt.year == year) & (df_kpi['Date'].dt.month >= start_m) & (df_kpi['Date'].dt.month <= end_m)].tail(13).copy()
df_prev = df_kpi[(df_kpi['Date'].dt.year == year-1) & (df_kpi['Date'].dt.month >= start_m) & (df_kpi['Date'].dt.month <= end_m)].tail(13).copy()
# Coverage indicators are informational only; they never modify financial inputs.
q_dates = list(df_curr['Date'])
p_dates = list(df_prev['Date'])
q_matched = bool(len(df_curr)) and len(df_curr) == len(df_prev)
q_missing_sundays = sorted(set(df_curr['Date'].dt.normalize()) - set(pd.to_datetime(df_sundays['Date'], errors='coerce'))) if not df_sundays.empty else list(df_curr['Date'])
q_adjustment_complete = not (apples_to_apples and year == 2026 and q_missing_sundays)
required_health = {'Inside sales': ['Weekly Inside sales w/o lottery', 'INSIDE SALES'], 'Shipping sales': ['Total Shipping Sales'], 'Vape sales': ['VAPE SALES']}
checks = []
for frame, report_year in [(df_curr, year), (df_prev, year-1)]:
    checks.extend((ok, f'{report_year}: {message}') for ok, message in validate_kpi_records(frame, required_health))
    labor_col = next((c for c in frame.columns if re.sub(r'[^a-zA-Z0-9]', '', c).lower() == 'totallaborunder'), None)
    if labor_col is None or frame[labor_col].apply(clean_numeric_val).sum() == 0:
        checks.extend((ok, f'{report_year}: {message}') for ok,message in validate_kpi_records(frame, {'Store payroll': ['Store Payroll 100hrs $2100'], 'Shipping payroll': ['Shipping Payroll']}, False)[2:])
    else:
        missing = frame[labor_col].apply(weekly_number).isna().sum()
        checks.append((missing == 0, f'{report_year}: Total Labor Under — {missing} missing value(s)'))
checks.append((q_matched, 'Comparable weekly record counts' if q_matched else 'Quarterly record counts differ'))
if apples_to_apples and year == 2026:
    checks.append((q_adjustment_complete, 'Sunday coverage for selected weeks' if q_adjustment_complete else f'{len(q_missing_sundays)} weekly dates lack Sunday records'))
show_data_health(checks, 'Quarterly data health')
if df_curr.empty:
    st.info('No weekly KPI records for this quarter.')
    st.stop()
if not q_matched:
    st.warning('Quarterly week counts differ; comparison is provisional.')
if not q_adjustment_complete:
    st.warning('Sunday PDF coverage is incomplete; adjusted sales are provisional.')

# Pull inside sales w/o lottery
inside_names = ['Weekly Inside sales w/o lottery', 'INSIDE SALES']
gross_inside_curr = get_col_sum(df_curr, inside_names)
gross_inside_prev = get_col_sum(df_prev, inside_names)

shipping_curr = get_col_sum(df_curr, ['Total Shipping Sales'])
shipping_prev = get_col_sum(df_prev, ['Total Shipping Sales'])

# Pull Total Labor Under directly from sheet
total_labor_curr = get_col_sum(df_curr, ['Total Labor Under'])
if total_labor_curr == 0.0:
    total_labor_curr = get_col_sum(df_curr, ['Store Payroll 100hrs $2100']) + get_col_sum(df_curr, ['Shipping Payroll'])

total_labor_prev = get_col_sum(df_prev, ['Total Labor Under'])
if total_labor_prev == 0.0:
    total_labor_prev = get_col_sum(df_prev, ['Store Payroll 100hrs $2100']) + get_col_sum(df_prev, ['Shipping Payroll'])

vape_curr = get_col_sum(df_curr, ['VAPE SALES'])
vape_prev = get_col_sum(df_prev, ['VAPE SALES'])

total_sales_curr = gross_inside_curr + shipping_curr
total_sales_prev = gross_inside_prev + shipping_prev

trans_count_curr = get_col_sum(df_curr, ['INSIDE TRANS COUNT'])
parcels_curr = get_col_sum(df_curr, ['Total Parcels'])


# Dynamic Normalization:
# Q1 & Q2 2026: Vape is deducted because vape launched late May 2025.
# Q3 2026 onwards: Vape is INCLUDED because both years had full vape operations.
if apples_to_apples and year == 2026:
    if quarter in ["Q1", "Q2"]:
        vape_deduction_curr = vape_curr
        vape_deduction_prev = vape_prev
        sunday_deduction_to_use = sunday_net_deduction
        vape_status_label = "Deducted (Vape Launched May '25)"
    else:
        vape_deduction_curr = 0.0
        vape_deduction_prev = 0.0
        sunday_deduction_to_use = sunday_gross
        vape_status_label = "Included (Active in Both Years)"

    adjusted_inside_curr = gross_inside_curr - vape_deduction_curr - sunday_deduction_to_use
    adjusted_inside_prev = gross_inside_prev - vape_deduction_prev
else:
    vape_deduction_curr = 0.0
    vape_deduction_prev = 0.0
    sunday_deduction_to_use = 0.0
    adjusted_inside_curr = gross_inside_curr
    adjusted_inside_prev = gross_inside_prev
    vape_status_label = "Unadjusted (Apples-to-Apples OFF)"

pct_inside_change = ((adjusted_inside_curr - adjusted_inside_prev) / adjusted_inside_prev) * 100 if adjusted_inside_prev != 0 else 0.0

# Total Labor Rate (Total Labor / Total Gross Sales)
labor_rate_curr = (total_labor_curr / total_sales_curr) * 100 if total_sales_curr != 0 else 0.0
labor_rate_prev = (total_labor_prev / total_sales_prev) * 100 if total_sales_prev != 0 else 0.0

# -------------------------------------------------------------
# 6. Bonus Calculations Engine
# -------------------------------------------------------------
def get_sales_bonus(growth):
    if growth >= 25.0:
        return 2500
    elif growth >= 20.0:
        return 2000
    elif growth >= 15.0:
        return 1500
    elif growth >= 8.0:
        return 1000
    elif growth >= 6.0:
        return 750
    elif growth >= 4.0:
        return 500
    return 0

def get_labor_bonus(rate):
    if rate <= 8.00:
        return 1000
    elif rate <= 9.00:
        return 750
    elif rate <= 11.00:
        return 500
    return 0

sales_bonus = get_sales_bonus(pct_inside_change)
labor_bonus = get_labor_bonus(labor_rate_curr) if total_sales_curr > 0 and total_labor_curr > 0 else 0
total_bonus = sales_bonus + labor_bonus

# -------------------------------------------------------------
# 7. Render Tabs
# -------------------------------------------------------------
tab1, tab2, tab3 = st.tabs([
    "Overview",
    "YoY Comparison",
    "Weekly Breakdown"
])

# -------------------------------------------------------------
# TAB 1: VISUAL EXECUTIVE DASHBOARD
# -------------------------------------------------------------
with tab1:
    # Executive overview uses the same quarter totals as the detailed tables.
    n = len(df_curr)
    planned = 13
    remaining = planned - n
    st.subheader(f"{quarter} {year} Performance Overview")
    st.caption(f"{n} of {planned} reporting weeks available · Through {df_curr['Date'].max():%b %d, %Y}")
    def q_delta(current, previous):
        return f"{(current / previous - 1)*100:+.2f}% YoY" if q_matched and previous else None
    def q_series(frame, names):
        for name in names:
            for col in frame.columns:
                if weekly_key(col) == weekly_key(name):
                    return frame[col].map(weekly_number).astype(float)
        return pd.Series(float('nan'), index=frame.index)
    def q_sum(frame, names):
        return q_series(frame, names).sum(min_count=1)
    def q_fmt(v, money=True):
        return 'Unavailable' if pd.isna(v) else (f'${v:,.2f}' if money else f'{v:,.2f}')
    # Owner preference: prioritize the comparable sales scorecard.
    with st.container(border=True):
        st.subheader('Apples-to-Apples Normalization Scorecard' if apples_to_apples and year == 2026 else 'Reported Store Sales Scorecard')
        comparable = q_matched and q_adjustment_complete and bool(adjusted_inside_prev)
        if not comparable:
            st.caption('Provisional figures — comparison coverage is incomplete or prior sales are unavailable.')
        # Preserve the five headline metrics from the original owner scorecard.
        score = st.columns(5)
        score[0].metric('Gross Inside Sales', q_fmt(gross_inside_curr))
        score[1].metric('Vape Deductions', q_fmt(-vape_deduction_curr))
        score[2].metric('Sunday Deductions', q_fmt(-sunday_deduction_to_use), f'{len(df_sundays)} Sundays detected', delta_color='off')
        score[3].metric('Adjusted Inside Sales' if apples_to_apples and year == 2026 else 'Reported Inside Sales', q_fmt(adjusted_inside_curr))
        score[4].metric('Normalized YoY' if apples_to_apples and year == 2026 else 'Reported YoY', f'{pct_inside_change:+.2f}%' if comparable else 'Unavailable', f'vs PY: {q_fmt(adjusted_inside_prev)}' if comparable else None, delta_color='off')
        st.table(pd.DataFrame({
            'Adjustment': ['Reported inside sales', 'Less: vape', 'Less: Sunday sales', 'Adjusted inside sales'],
            str(year): [q_fmt(v) for v in (gross_inside_curr, -vape_deduction_curr, -sunday_deduction_to_use, adjusted_inside_curr)],
            str(year-1): [q_fmt(v) if not df_prev.empty else 'Unavailable' for v in (gross_inside_prev, -vape_deduction_prev, 0, adjusted_inside_prev)]
        }))
        st.caption(vape_status_label if year == 2026 or not apples_to_apples else 'No approved normalization rule for this year; unadjusted sales shown.')
        with st.expander('Sunday source details', expanded=False):
            st.caption(f'Sunday gross extracted: ${sunday_gross:,.2f} · Sunday vape: ${sunday_vape:,.2f} · Net non-vape: ${sunday_net_deduction:,.2f}')
            if apples_to_apples and year == 2026:
                st.caption(f'Sunday PDF coverage: {n-len(q_missing_sundays)} of {n} included weeks.')
                if q_missing_sundays:
                    st.write('Missing Sunday dates: ' + ', '.join(pd.Timestamp(d).strftime('%b %d, %Y') for d in q_missing_sundays))
                else:
                    st.success('All included Sunday dates found in the PDF.')
    st.divider()
    st.markdown('#### Quarterly financial overview')
    c = st.columns(3)
    c[0].metric('Total gross sales', q_fmt(total_sales_curr), q_delta(total_sales_curr,total_sales_prev))
    c[1].metric('Total labor', q_fmt(total_labor_curr), q_delta(total_labor_curr,total_labor_prev), delta_color='inverse')
    c[2].metric('Total labor rate', f'{labor_rate_curr:.2f}%' if total_sales_curr else 'Unavailable', f'{labor_rate_curr-labor_rate_prev:+.2f} pp YoY' if q_matched and total_sales_prev else None, delta_color='inverse')
    st.caption('Apples-to-Apples: ' + ('ON' if apples_to_apples else 'OFF') + ' · ' + vape_status_label)
    st.divider()
    st.subheader('Quarterly Bonus Qualification')
    if remaining or not q_matched or not q_adjustment_complete:
        st.caption('Provisional calculation — not a final payout determination.')
    # Qualification indicators use the existing bonus engine, not hardcoded results.
    b1,b2,b3 = st.columns(3)
    sales_available = bool(adjusted_inside_prev)
    labor_available = bool(total_sales_curr and total_labor_curr)
    def bonus_indicator(col, label, amount, available, detail):
        col.metric(label, q_fmt(amount) if available else 'Unavailable')
        if not available:
            col.caption('Qualification unavailable')
        else:
            color = 'green' if amount > 0 else 'red'
            col.markdown(f':{color}[**{detail}**]')
    bonus_indicator(b1, 'Store sales bonus', sales_bonus, sales_available,
                    f'Core growth: {pct_inside_change:+.2f}%')
    bonus_indicator(b2, 'Labor rate bonus', labor_bonus, labor_available,
                    f'Total labor rate: {labor_rate_curr:.2f}%')
    bonus_indicator(b3, 'Combined bonus', total_bonus, sales_available and labor_available,
                    'Bonus qualified' if total_bonus > 0 else 'No bonus qualified')

    st.divider()
    st.markdown("#### Additional performance details")
    with st.expander('Sales & operational metrics', expanded=False):
        c = st.columns(2)
        c[0].metric('Store transactions', f'{trans_count_curr:,.0f}' if q_series(df_curr,['INSIDE TRANS COUNT']).notna().all() else 'Unavailable', f'Avg ticket: ${gross_inside_curr/trans_count_curr:,.2f}' if trans_count_curr else None, delta_color='off')
        c[1].metric('Parcels shipped', f'{parcels_curr:,.0f}' if q_series(df_curr,['Total Parcels']).notna().all() else 'Unavailable')
        st.markdown('#### Sales performance')
        c = st.columns(3)
        c[0].metric('Inside sales w/o lottery', q_fmt(gross_inside_curr), q_delta(gross_inside_curr,gross_inside_prev))
        c[1].metric('Vape sales', q_fmt(vape_curr), q_delta(vape_curr,vape_prev))
        c[2].metric('Shipping sales', q_fmt(shipping_curr), q_delta(shipping_curr,shipping_prev))
        st.markdown('#### Labor & efficiency')
        hours = q_sum(df_curr,['Labor Hours Total'])
        prev_hours = q_sum(df_prev,['Labor Hours Total'])
        c = st.columns(2)
        c[0].metric('Labor hours', q_fmt(hours,False), q_delta(hours,prev_hours) if pd.notna(hours) and pd.notna(prev_hours) else None, delta_color='inverse')
        # Weekly labor/store transaction is averaged, not total labor divided by store transactions.
        per_trans = q_series(df_curr,['Labor $ / Store Transaction']).mean()
        c[1].metric('Avg weekly labor / store transaction', q_fmt(per_trans))
    with st.expander('Quarterly sales goal tracker', expanded=False):
        # Read current weekly goals from the same CSV, not fixed numeric targets.
        raw_rows = list(csv.reader(io.StringIO(csv_text or '')))
        goal_row = next((r for r in raw_rows if r and r[0].strip().lower()=='goal'), [])
        header = next((r for r in raw_rows if r and r[0].strip()=='Date'), [])
        goals = {weekly_key(h):weekly_number(v) for h,v in zip(header,goal_row)}
        st.caption('Targets use current weekly goals × scheduled reporting weeks. Historical goal changes are not applied to these planning estimates.')
        for label,names,actual in [('Inside sales w/o lottery',inside_names,gross_inside_curr),('Vape sales',['VAPE SALES'],vape_curr),('Shipping sales',['Total Shipping Sales'],shipping_curr)]:
            goal = next((goals[weekly_key(k)] for k in names if goals.get(weekly_key(k)) is not None),None)
            if goal is None or goal <= 0:
                st.caption(f'{label}: no positive weekly goal configured.')
                continue
            target = goal * planned
            gap = max(0,target-actual)
            st.markdown(f'**{label}**')
            st.progress(min(1,max(0,actual/target)), text=f'{actual/target:.1%} of quarter target')
            cols = st.columns(3)
            cols[0].metric('Actual / target',f'${actual:,.0f} / ${target:,.0f}')
            cols[1].metric('Remaining target',q_fmt(gap))
            cols[2].metric('Required per remaining week',q_fmt(gap/remaining) if remaining else 'Quarter complete')
            if remaining:
                st.caption(f'Run-rate projection: ${actual/n*planned:,.2f} (estimate based on available weeks).')
    with st.expander('Quarterly performance trends', expanded=False):
        trend_options = {'Inside sales':inside_names,'Vape sales':['VAPE SALES'],'Shipping sales':['Total Shipping Sales'],'Labor hours':['Labor Hours Total'],'Average inside ticket':['Avg Ticket order inside'],'Labor / store transaction':['Labor $ / Store Transaction']}
        chosen = st.selectbox('Metric',list(trend_options),key='quarter_trend_metric')
        names = trend_options[chosen]
        trend = pd.DataFrame(index=range(1,planned+1))
        for label,frame,dates in [(str(year),df_curr,q_dates),(str(year-1),df_prev,p_dates)]:
            vals = q_series(frame,names)
            lookup = dict(zip(frame['Date'],vals))
            trend[label] = ([lookup.get(d,float('nan')) for d in dates] + [float('nan')]*planned)[:planned]
        goal = next((goals[weekly_key(k)] for k in names if goals.get(weekly_key(k)) is not None),None)
        if goal is not None: trend['Current weekly goal'] = goal
        trend.index.name = 'Reporting week'
        st.line_chart(trend, color=["#4f46e5", "#94a3b8", "#16a34a"] if len(trend.columns) == 3 else ["#4f46e5", "#94a3b8"])

# -------------------------------------------------------------
# TAB 2: EXACT ALTERNATING COLOR TABLES + 1-SHEET EXCEL EXPORT
# -------------------------------------------------------------
with tab2:
    labor_diff = total_labor_curr - total_labor_prev
    labor_pct = (labor_diff / total_labor_prev) * 100 if total_labor_prev != 0 else 0.0

    t1_rows = [
        {
            "name": f"Total {quarter} Sales",
            "curr": total_sales_curr,
            "prev": total_sales_prev,
            "diff": total_sales_curr - total_sales_prev,
            "pct": ((total_sales_curr - total_sales_prev) / total_sales_prev) * 100 if total_sales_prev != 0 else None,
            "is_currency": True
        },
        {
            "name": "Net Inside Store Sales",
            "curr": adjusted_inside_curr,
            "prev": adjusted_inside_prev,
            "diff": adjusted_inside_curr - adjusted_inside_prev,
            "pct": pct_inside_change,
            "is_currency": True
        },
        {
            "name": "Shipping Revenue",
            "curr": shipping_curr,
            "prev": shipping_prev,
            "diff": shipping_curr - shipping_prev,
            "pct": ((shipping_curr - shipping_prev) / shipping_prev) * 100 if shipping_prev != 0 else None,
            "is_currency": True
        },
        {
            "name": f"{quarter} Total Labor (Store + Shipping Payroll)",
            "curr": total_labor_curr,
            "prev": total_labor_prev,
            "diff": labor_diff,
            "pct": labor_pct if total_labor_prev != 0 else None,
            "is_currency": True
        },
        {
            "name": "Labor Rate (Total Labor / Total Sales)",
            "curr": labor_rate_curr,
            "prev": labor_rate_prev,
            "diff": labor_rate_curr - labor_rate_prev,
            "pct": None,
            "is_currency": False,
            "is_rate": True
        },
        {
            "name": "Total Qualified Bonus" if q_matched and q_adjustment_complete and len(df_curr)==13 else "Provisional Bonus",
            "curr": total_bonus,
            "prev": None,
            "diff": None,
            "pct": None,
            "is_currency": True,
            "custom_note": f"Sales: ${sales_bonus:,.2f} - Labor:${labor_bonus:,.2f}"
        }
    ]

    vape_diff = vape_deduction_curr - vape_deduction_prev
    vape_pct = (vape_diff / vape_deduction_prev) * 100 if vape_deduction_prev != 0 else None

    t2_rows = [
        {
            "name": "Inside Sales (Gross)",
            "curr": gross_inside_curr,
            "prev": gross_inside_prev,
            "diff": gross_inside_curr - gross_inside_prev,
            "pct": ((gross_inside_curr - gross_inside_prev) / gross_inside_prev) * 100 if gross_inside_prev != 0 else None,
            "is_currency": True
        },
        {
            "name": "Vape Sales Deductions",
            "curr": -vape_deduction_curr,
            "prev": -vape_deduction_prev,
            "diff": -vape_diff,
            "pct": vape_pct,
            "is_currency": True
        },
        {
            "name": "Sunday Sales Deductions",
            "curr": -sunday_deduction_to_use,
            "prev": 0.0,
            "diff": -sunday_deduction_to_use,
            "pct": None,
            "is_currency": True
        },
        {
            "name": "Total Net Inside Store Sales",
            "curr": adjusted_inside_curr,
            "prev": adjusted_inside_prev,
            "diff": adjusted_inside_curr - adjusted_inside_prev,
            "pct": pct_inside_change,
            "is_currency": True
        }
    ]

    # Variance colors reflect business direction, not the arithmetic sign alone.
    def variance_class(row, value):
        if value is None or value == 0 or row['name'] in ('Vape Sales Deductions', 'Sunday Sales Deductions'):
            return ''
        lower_is_better = row.get('is_rate', False) or 'Total Labor (Store + Shipping Payroll)' in row['name']
        return 'pos-val' if (value < 0 if lower_is_better else value > 0) else 'neg-val'

    def render_clean_html_table(title_text, headers, rows_data):
        lines = []
        lines.append('<table class="custom-table">')
        lines.append('<thead>')
        lines.append('<tr>')
        lines.append(f'<th colspan="{len(headers)}" class="sec-header">{title_text}</th>')
        lines.append('</tr>')
        lines.append('<tr>')
        for h in headers:
            align = "left" if h in ["Metric", "Category", "Date"] else "right"
            lines.append(f'<th class="col-header" style="text-align:{align};">{h}</th>')
        lines.append('</tr>')
        lines.append('</thead>')
        lines.append('<tbody>')
        
        for idx, row in enumerate(rows_data):
            row_cls = "even-row" if idx % 2 == 0 else "odd-row"
            if row["name"].startswith(("Total Net Inside", "Total Qualified Bonus", "Provisional Bonus")):
                row_cls = "total-row"
            lines.append(f'<tr class="{row_cls}">')
            lines.append(f'<td style="text-align:left; font-weight:bold;">{row["name"]}</td>')
            
            if row.get("is_rate"):
                curr_str = f"{row['curr']:.2f}%"
            elif row.get("is_currency"):
                curr_str = f"${row['curr']:,.2f}" if row['curr'] is not None else "-"
            else:
                curr_str = str(row['curr'])
            lines.append(f'<td style="text-align:right;">{curr_str}</td>')
            
            if row.get("is_rate"):
                prev_str = f"{row['prev']:.2f}%"
            elif row.get("is_currency"):
                prev_str = f"${row['prev']:,.2f}" if row['prev'] is not None else "-"
            else:
                prev_str = str(row['prev']) if row['prev'] is not None else "-"
            lines.append(f'<td style="text-align:right;">{prev_str}</td>')
            
            if row.get("custom_note"):
                lines.append(f'<td style="text-align:right;">{row["custom_note"]}</td>')
            elif row.get("is_rate"):
                val = row['diff']
                cls = variance_class(row, val)
                lines.append(f'<td style="text-align:right;" class="{cls}">{val:+.2f} pp</td>')
            elif row['diff'] is not None:
                val = row['diff']
                cls = variance_class(row, val)
                lines.append(f'<td style="text-align:right;" class="{cls}">${val:+,.2f}</td>')
            else:
                lines.append('<td style="text-align:right;">-</td>')
                
            if row['pct'] is not None:
                val = row['pct']
                cls = variance_class(row, val)
                lines.append(f'<td style="text-align:right;" class="{cls}">{val:+.2f}%</td>')
            else:
                lines.append('<td style="text-align:right;">-</td>')
                
            lines.append('</tr>')
        lines.append('</tbody>')
        lines.append('</table>')
        return "".join(lines)

    headers_5col = ["Metric", f"{quarter} {year}", f"{quarter} {year-1}", "Gain/Loss ($)", "Gain/Loss (%)"]
    st.html(render_clean_html_table(f"1. EXECUTIVE OVERVIEW ({quarter} {year} vs {quarter} {year-1})", headers_5col, t1_rows))

    headers_t2 = ["Category", f"{quarter} {year}", f"{quarter} {year-1}", "Gain/Loss ($)", "Gain/Loss (%)"]
    st.html(render_clean_html_table("2. INSIDE SALES PERFORMANCE (YOY)", headers_t2, t2_rows))

    # 3. Sunday Sales Deep Dive Table
    if not df_sundays.empty:
        sun_headers = ["Date", "Gross Sunday Total", "Vape Portion", "Sunday Non-Vape Sales"]
        slines = []
        slines.append('<table class="custom-table">')
        slines.append('<thead>')
        slines.append('<tr>')
        slines.append(f'<th colspan="4" class="sec-header">3. {quarter} {year} SUNDAY SALES DEEP DIVE</th>')
        slines.append('</tr>')
        slines.append('<tr>')
        for h in sun_headers:
            align = "left" if h == "Date" else "right"
            slines.append(f'<th class="col-header" style="text-align:{align};">{h}</th>')
        slines.append('</tr>')
        slines.append('</thead>')
        slines.append('<tbody>')
        
        for idx, r in df_sundays.iterrows():
            row_cls = "even-row" if idx % 2 == 0 else "odd-row"
            slines.append(f'<tr class="{row_cls}">')
            slines.append(f'<td style="text-align:left;">{r["Date"]}</td>')
            slines.append(f'<td style="text-align:right;">${r["Gross_Total"]:,.2f}</td>')
            slines.append(f'<td style="text-align:right;">${r["Vape_Sales"]:,.2f}</td>')
            slines.append(f'<td style="text-align:right;">${r["Net_Alcohol"]:,.2f}</td>')
            slines.append('</tr>')
            
        slines.append('<tr class="total-row">')
        slines.append('<td style="text-align:left;">TOTAL</td>')
        slines.append(f'<td style="text-align:right;">${sunday_gross:,.2f}</td>')
        slines.append(f'<td style="text-align:right;">${sunday_vape:,.2f}</td>')
        slines.append(f'<td style="text-align:right;">${sunday_net_deduction:,.2f}</td>')
        slines.append('</tr>')
        slines.append('</tbody>')
        slines.append('</table>')
        
        st.html("".join(slines))
    else:
        st.info(f"Drop `{year}_{quarter}.pdf` into your repository or the sidebar to populate the 13-week Sunday table!")

    # -------------------------------------------------------------
    # BUILD SINGLE-SHEET EXCEL (.XLSX) REPLICATING ATTACHMENT 2
    # -------------------------------------------------------------
    st.divider()

    def build_executive_excel():
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = f"{quarter} {year} Executive Report"
        ws.views.sheetView[0].showGridLines = True

        title_fill = PatternFill(start_color="1E3A47", end_color="1E3A47", fill_type="solid")
        title_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")

        header_fill = PatternFill(start_color="5A738E", end_color="5A738E", fill_type="solid")
        header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")

        row_even_fill = PatternFill(start_color="F2F5F8", end_color="F2F5F8", fill_type="solid")
        row_odd_fill = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")

        font_bold = Font(name="Calibri", size=11, bold=True)
        font_regular = Font(name="Calibri", size=11)
        font_green = Font(name="Calibri", size=11, bold=True, color="008000")
        font_red = Font(name="Calibri", size=11, bold=True, color="CC0000")

        thin_border = Border(
            left=Side(style='thin', color='D0D7DE'),
            right=Side(style='thin', color='D0D7DE'),
            top=Side(style='thin', color='D0D7DE'),
            bottom=Side(style='thin', color='D0D7DE')
        )

        align_left = Alignment(horizontal='left', vertical='center')
        align_right = Alignment(horizontal='right', vertical='center')

        cur_row = 1

        def write_section(title, headers, rows):
            nonlocal cur_row
            ws.merge_cells(start_row=cur_row, start_column=1, end_row=cur_row, end_column=len(headers))
            for c in range(1, len(headers) + 1):
                cell = ws.cell(row=cur_row, column=c)
                cell.fill = title_fill
                cell.font = title_font
                cell.alignment = align_left
                cell.border = thin_border
            ws.cell(row=cur_row, column=1, value=title)
            cur_row += 1

            for c_idx, h in enumerate(headers, 1):
                cell = ws.cell(row=cur_row, column=c_idx, value=h)
                cell.fill = header_fill
                cell.font = header_font
                cell.alignment = align_left if c_idx == 1 else align_right
                cell.border = thin_border
            cur_row += 1

            for r_idx, r in enumerate(rows):
                fill = row_even_fill if r_idx % 2 == 0 else row_odd_fill
                
                c1 = ws.cell(row=cur_row, column=1, value=r["name"])
                c1.fill = fill
                c1.font = font_bold
                c1.alignment = align_left
                c1.border = thin_border

                c2 = ws.cell(row=cur_row, column=2, value=r["curr"])
                c2.fill = fill
                c2.font = font_regular
                c2.alignment = align_right
                c2.border = thin_border
                if r.get("is_rate"):
                    c2.number_format = '0.00%'
                    c2.value = r["curr"] / 100.0 if r["curr"] is not None else ""
                elif r.get("is_currency"):
                    c2.number_format = '$#,##0.00'

                c3 = ws.cell(row=cur_row, column=3, value=r["prev"])
                c3.fill = fill
                c3.font = font_regular
                c3.alignment = align_right
                c3.border = thin_border
                if r.get("is_rate"):
                    c3.number_format = '0.00%'
                    c3.value = r["prev"] / 100.0 if r["prev"] is not None else ""
                elif r.get("is_currency"):
                    c3.number_format = '$#,##0.00'

                c4 = ws.cell(row=cur_row, column=4)
                c4.fill = fill
                c4.alignment = align_right
                c4.border = thin_border
                if r.get("custom_note"):
                    c4.value = r["custom_note"]
                    c4.font = font_regular
                elif r.get("is_rate"):
                    c4.value = f"{r['diff']:+.2f} pp"
                    c4.font = {"pos-val": font_green, "neg-val": font_red}.get(variance_class(r, r["diff"]), font_regular)
                elif r['diff'] is not None:
                    c4.value = r['diff']
                    c4.number_format = '$#,##0.00;($#,##0.00);"-"'
                    c4.font = {"pos-val": font_green, "neg-val": font_red}.get(variance_class(r, r["diff"]), font_regular)
                else:
                    c4.value = "-"
                    c4.font = font_regular

                c5 = ws.cell(row=cur_row, column=5)
                c5.fill = fill
                c5.alignment = align_right
                c5.border = thin_border
                if r['pct'] is not None:
                    c5.value = r['pct'] / 100.0
                    c5.number_format = '+0.00%;-0.00%;0.00%'
                    c5.font = {"pos-val": font_green, "neg-val": font_red}.get(variance_class(r, r["pct"]), font_regular)
                else:
                    c5.value = "-"
                    c5.font = font_regular

                cur_row += 1

            cur_row += 2

        write_section(f"1. EXECUTIVE OVERVIEW ({quarter} {year} vs {quarter} {year-1})", headers_5col, t1_rows)
        write_section("2. INSIDE SALES PERFORMANCE (YOY)", headers_t2, t2_rows)

        if not df_sundays.empty:
            sun_headers = ["Date", "Gross Sunday Total", "Vape Portion", "Sunday Non-Vape Sales"]
            ws.merge_cells(start_row=cur_row, start_column=1, end_row=cur_row, end_column=4)
            for c in range(1, 5):
                cell = ws.cell(row=cur_row, column=c)
                cell.fill = title_fill
                cell.font = title_font
                cell.alignment = align_left
                cell.border = thin_border
            ws.cell(row=cur_row, column=1, value=f"3. {quarter} {year} SUNDAY SALES DEEP DIVE")
            cur_row += 1

            for c_idx, h in enumerate(sun_headers, 1):
                cell = ws.cell(row=cur_row, column=c_idx, value=h)
                cell.fill = header_fill
                cell.font = header_font
                cell.alignment = align_left if c_idx == 1 else align_right
                cell.border = thin_border
            cur_row += 1

            for s_idx, sr in df_sundays.iterrows():
                fill = row_even_fill if s_idx % 2 == 0 else row_odd_fill
                c1 = ws.cell(row=cur_row, column=1, value=sr['Date'])
                c1.fill = fill
                c1.font = font_regular
                c1.alignment = align_left
                c1.border = thin_border

                for ci, k in enumerate(['Gross_Total', 'Vape_Sales', 'Net_Alcohol'], 2):
                    cell = ws.cell(row=cur_row, column=ci, value=sr[k])
                    cell.fill = fill
                    cell.font = font_regular
                    cell.alignment = align_right
                    cell.border = thin_border
                    cell.number_format = '$#,##0.00'
                cur_row += 1

            tot_row = ws.cell(row=cur_row, column=1, value="TOTAL")
            tot_row.font = font_bold
            tot_row.alignment = align_left
            tot_row.fill = row_even_fill
            tot_row.border = thin_border

            for ci, val in enumerate([sunday_gross, sunday_vape, sunday_net_deduction], 2):
                cell = ws.cell(row=cur_row, column=ci, value=val)
                cell.font = font_bold
                cell.fill = row_even_fill
                cell.alignment = align_right
                cell.border = thin_border
                cell.number_format = '$#,##0.00'

        for col in ws.columns:
            max_len = max(len(str(cell.value or '')) for cell in col)
            col_letter = get_column_letter(col[0].column)
            ws.column_dimensions[col_letter].width = max(max_len + 4, 18)

        buf = io.BytesIO()
        wb.save(buf)
        return buf.getvalue()

    excel_bytes = build_executive_excel()

    st.download_button(
        label=f"📥 Download {quarter} {year} All Executive Tables (.xlsx)",
        data=excel_bytes,
        file_name=f"Liquors_Ventures_{quarter}_{year}_Executive_Report.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )

# -------------------------------------------------------------
# TAB 3: WEEKLY SALES DATA BREAKDOWN
# Raw weekly records; no changes to quarterly calculations.
# -------------------------------------------------------------
with tab3:
    # Original weekly line items: exact source columns and original totals.
    # Native Streamlit tables retain interactive sorting and scrolling.
    st.subheader(f"13-Week Data Points from Weekly KPIs ({year} vs {year-1})")
    numeric_display = [
        inside_names[0], 'Total Shipping Sales', 'Total Weekly Sales with out Lottery',
        'VAPE SALES', r'Store Payroll 100hrs \$2100', 'Shipping Payroll', 'Total Labor Under'
    ]
    left, right = st.columns(2, gap='medium')
    for panel, frame, report_year in [(left, df_curr, year), (right, df_prev, year-1)]:
        with panel:
            st.markdown(f'<div style="background:linear-gradient(135deg,#1e1b4b,#312e81);color:white;padding:12px 16px;border-radius:10px;margin-bottom:10px"><strong>{quarter} {report_year} Weekly Line Items</strong><br><small style="color:#c7d2fe">{len(frame)} weekly records</small></div>', unsafe_allow_html=True)
            columns = [c for c in ['Date'] + numeric_display if c in frame.columns]
            data = frame[columns].copy()
            data['Date'] = data['Date'].dt.strftime('%Y-%m-%d')
            totals = {'Date': 'TOTAL'}
            for col in columns[1:]:
                data[col] = data[col].apply(clean_numeric_val)
                totals[col] = float(data[col].sum())
            data = pd.concat([data, pd.DataFrame([totals])], ignore_index=True)
            def row_style(row):
                return ['background-color: #dceaf3; color: #17364a; font-weight: bold' if row['Date'] == 'TOTAL' else ('background-color: #f3f7fa; color: #17364a' if row.name % 2 == 0 else 'background-color: #ffffff; color: #17364a')] * len(row)
            styled = data.style.apply(row_style, axis=1)
            st.dataframe(styled, column_config={c: st.column_config.NumberColumn(c, format='dollar') for c in columns[1:]}, width='stretch', hide_index=True, height=min(600, 36 + 35 * len(data)))
    st.caption('Reported weekly KPIs before Apples-to-Apples adjustments. Click a column header to sort.')
