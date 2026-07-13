#!/usr/bin/env python3
"""Waste Ledger Management — kg-based billing with PDF statement of account"""

import utils.http_session
import utils.transport
import utils.session
import tkinter as tk
from tkinter import ttk, messagebox, filedialog
import sqlite3, os, sys, calendar, re, threading, zipfile, tempfile
from datetime import datetime
from collections import Counter

try:
    import openpyxl
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    EXCEL_OK = True
except ImportError:
    EXCEL_OK = False

try:
    from reportlab.lib.pagesizes import A4
    from reportlab.lib import colors as RC
    from reportlab.lib.units import cm, mm
    from reportlab.platypus import (SimpleDocTemplate, Table, TableStyle,
                                    Paragraph, Spacer, KeepInFrame)
    from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
    from reportlab.lib.enums import TA_CENTER, TA_LEFT
    PDF_OK = True
except ImportError:
    PDF_OK = False

try:
    from PIL import Image, ImageTk
    PIL_OK = True
except ImportError:
    PIL_OK = False

try:
    from matplotlib.figure import Figure
    from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
    import matplotlib
    matplotlib.rcParams.update({'toolbar': 'None', 'figure.max_open_warning': 0})
    MPL_OK = True
except ImportError:
    MPL_OK = False

# ═══════════════════════════ DATABASE ════════════════════════════════

def _db():
    base = (os.path.dirname(sys.executable) if getattr(sys, 'frozen', False)
            else os.path.dirname(os.path.abspath(__file__)))
    return os.path.join(base, 'billing_data.db')

# Hidden backup stored in user AppData so it survives DB deletion
_BACKUP_DIR = os.path.join(os.environ.get('APPDATA', os.path.expanduser('~')),
                            'WasteLedgerManagement')
_BACKUP_DB  = os.path.join(_BACKUP_DIR, 'billing_data.bak')
_DB_PASSWORD = 'pokemon_1234'

def _db_backup():
    """Silently copy live DB → backup after every successful startup."""
    import shutil
    try:
        os.makedirs(_BACKUP_DIR, exist_ok=True)
        if os.path.exists(_db()):
            shutil.copy2(_db(), _BACKUP_DB)
    except Exception:
        pass

def _db_guard(root):
    """If DB is missing but a backup exists, require the admin password
    before allowing a fresh start; otherwise restore the backup silently."""
    import shutil
    if os.path.exists(_db()):
        _db_backup()   # DB present — refresh backup
        return

    if not os.path.exists(_BACKUP_DB):
        return         # first ever launch, nothing to protect

    # ── DB was deleted; backup exists — show password gate ──
    dlg = tk.Toplevel(root)
    dlg.title('Database Missing')
    dlg.resizable(False, False)
    dlg.grab_set()
    dlg.attributes('-topmost', True)
    W, H = 420, 240
    sw, sh = dlg.winfo_screenwidth(), dlg.winfo_screenheight()
    dlg.geometry(f'{W}x{H}+{(sw-W)//2}+{(sh-H)//2}')
    dlg.configure(bg='#1E293B')

    confirmed = {'ok': False}

    tk.Label(dlg, text='Database File Missing',
             font=('Segoe UI', 13, 'bold'), bg='#1E293B', fg='#EF4444').pack(pady=(22,4))
    tk.Label(dlg,
             text='The data file was removed.\n'
                  'Enter the admin password to permanently reset all data,\n'
                  'or close this dialog to restore your data automatically.',
             font=('Segoe UI', 9), bg='#1E293B', fg='#CBD5E1',
             justify='center').pack(pady=(0,12))

    pv = tk.StringVar()
    pe = tk.Entry(dlg, textvariable=pv, show='*', font=('Segoe UI', 11),
                  bg='#0F172A', fg='#E2E8F0', insertbackground='#E2E8F0',
                  relief='solid', bd=1, width=26)
    pe.pack(pady=(0,6)); pe.focus_set()

    err = tk.Label(dlg, text='', font=('Segoe UI', 8),
                   bg='#1E293B', fg='#EF4444')
    err.pack()

    def _confirm(e=None):
        if pv.get() == _DB_PASSWORD:
            confirmed['ok'] = True
            dlg.destroy()
        else:
            err.config(text='Incorrect password.')
            pv.set('')

    pe.bind('<Return>', _confirm)
    bf = tk.Frame(dlg, bg='#1E293B'); bf.pack(pady=10)
    tk.Button(bf, text='Reset Data', command=_confirm,
              bg='#EF4444', fg='white', font=('Segoe UI', 10),
              relief='flat', padx=14, pady=5, cursor='hand2').pack(side='left', padx=8)
    tk.Button(bf, text='Restore My Data', command=dlg.destroy,
              bg='#334155', fg='#E2E8F0', font=('Segoe UI', 10),
              relief='flat', padx=14, pady=5, cursor='hand2').pack(side='left', padx=8)

    root.wait_window(dlg)

    if not confirmed['ok']:
        # Restore backup silently
        try:
            os.makedirs(os.path.dirname(_db()), exist_ok=True)
            shutil.copy2(_BACKUP_DB, _db())
        except Exception:
            pass

def _q(sql, p=(), *, one=False, many=False, rid=False):
    c = sqlite3.connect(_db())
    c.row_factory = sqlite3.Row
    try:
        c.execute("PRAGMA foreign_keys=ON")
        cur = c.execute(sql, p)
        if one:    result = cur.fetchone()
        elif many: result = cur.fetchall() or []
        elif rid:  result = cur.lastrowid
        else:      result = None
        c.commit(); return result
    except Exception:
        c.rollback(); raise
    finally:
        c.close()

def init_db():
    c = sqlite3.connect(_db())
    try:
        c.executescript("""
        CREATE TABLE IF NOT EXISTS settings(key TEXT PRIMARY KEY, value TEXT DEFAULT '');
        CREATE TABLE IF NOT EXISTS bank_accounts(
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            bank TEXT NOT NULL, acct_name TEXT NOT NULL,
            acct_num TEXT NOT NULL, sort_order INTEGER DEFAULT 0
        );
        CREATE TABLE IF NOT EXISTS tenants(
            id        INTEGER PRIMARY KEY AUTOINCREMENT,
            name      TEXT UNIQUE NOT NULL,
            type      TEXT DEFAULT '',
            logo_path TEXT DEFAULT '',
            rate      REAL DEFAULT 0,
            vat_on    INTEGER DEFAULT 0,
            vat_pct   REAL DEFAULT 12.0,
            wht_on    INTEGER DEFAULT 0,
            wht_pct   REAL DEFAULT 2.0,
            status    TEXT DEFAULT 'active',
            notes     TEXT DEFAULT ''
        );
        CREATE TABLE IF NOT EXISTS consumption(
            id  INTEGER PRIMARY KEY AUTOINCREMENT,
            tid INTEGER NOT NULL REFERENCES tenants(id) ON DELETE CASCADE,
            dt  TEXT NOT NULL,
            kg  REAL DEFAULT 0,
            UNIQUE(tid, dt)
        );
        CREATE TABLE IF NOT EXISTS bills(
            id      INTEGER PRIMARY KEY AUTOINCREMENT,
            tid     INTEGER NOT NULL REFERENCES tenants(id) ON DELETE CASCADE,
            label   TEXT, p_start TEXT, p_end TEXT,
            kg      REAL, rate REAL, gross REAL,
            vatable REAL, vat REAL, wht REAL, total REAL,
            ts      TEXT DEFAULT(datetime('now','localtime'))
        );
        """)
        for sql in [
            "ALTER TABLE tenants ADD COLUMN type TEXT DEFAULT ''",
            "ALTER TABLE tenants ADD COLUMN logo_path TEXT DEFAULT ''",
            "ALTER TABLE tenants ADD COLUMN wht_on INTEGER DEFAULT 0",
            "ALTER TABLE tenants ADD COLUMN wht_pct REAL DEFAULT 2.0",
            "ALTER TABLE tenants ADD COLUMN status TEXT DEFAULT 'active'",
        ]:
            try: c.execute(sql)
            except: pass
        for k, v in [('company_name', 'West to East Hauling Services'),
                     ('company_address', '249 Real St. Pulanglupa Uno Las Pinas City'),
                     ('company_phone', '+639178062785')]:
            c.execute("INSERT OR IGNORE INTO settings(key,value) VALUES(?,?)", (k, v))
        c.commit()
    finally:
        c.close()

# ── Settings ──────────────────────────────────────────────────────────
def get_setting(key, default=''):
    r = _q("SELECT value FROM settings WHERE key=?", (key,), one=True)
    return r['value'] if r else default

def set_setting(key, value):
    _q("INSERT OR REPLACE INTO settings(key,value) VALUES(?,?)", (key, value))

# ── Bank accounts ─────────────────────────────────────────────────────
def db_banks(): return _q("SELECT * FROM bank_accounts ORDER BY sort_order,id", many=True)
def db_add_bank(bank, an, num): _q("INSERT INTO bank_accounts(bank,acct_name,acct_num) VALUES(?,?,?)", (bank,an,num))
def db_del_bank(i): _q("DELETE FROM bank_accounts WHERE id=?", (i,))
def db_upd_bank(i, bank, an, num): _q("UPDATE bank_accounts SET bank=?,acct_name=?,acct_num=? WHERE id=?", (bank,an,num,i))

# ── Tenants ───────────────────────────────────────────────────────────
def db_tenants(): return _q("SELECT * FROM tenants ORDER BY name", many=True)
def db_tenant(i): return _q("SELECT * FROM tenants WHERE id=?", (i,), one=True)
def db_del_tenant(i): _q("DELETE FROM tenants WHERE id=?", (i,))

def db_save_tenant(tid, name, typ, logo, rate, vat_on, vat_pct, wht_on, wht_pct, status, notes):
    if tid:
        _q("UPDATE tenants SET name=?,type=?,logo_path=?,rate=?,vat_on=?,vat_pct=?,wht_on=?,wht_pct=?,status=?,notes=? WHERE id=?",
           (name,typ,logo,rate,int(vat_on),vat_pct,int(wht_on),wht_pct,status,notes,tid))
    else:
        return _q("INSERT INTO tenants(name,type,logo_path,rate,vat_on,vat_pct,wht_on,wht_pct,status,notes) VALUES(?,?,?,?,?,?,?,?,?,?)",
                  (name,typ,logo,rate,int(vat_on),vat_pct,int(wht_on),wht_pct,status,notes), rid=True)

def db_get_or_create(name):
    r = _q("SELECT id FROM tenants WHERE name=?", (name,), one=True)
    return r['id'] if r else _q("INSERT INTO tenants(name) VALUES(?)", (name,), rid=True)

# ── Consumption ───────────────────────────────────────────────────────
def db_upsert(tid, dt, kg):
    _q("INSERT INTO consumption(tid,dt,kg) VALUES(?,?,?) ON CONFLICT(tid,dt) DO UPDATE SET kg=excluded.kg",
       (tid, dt, kg))

def db_del_con(cid): _q("DELETE FROM consumption WHERE id=?", (cid,))

def db_month_data(tid, year, month):
    days = calendar.monthrange(year, month)[1]
    start, end = f'{year}-{month:02d}-01', f'{year}-{month:02d}-{days:02d}'
    rows = _q("SELECT id,dt,kg FROM consumption WHERE tid=? AND dt BETWEEN ? AND ? ORDER BY dt",
              (tid, start, end), many=True)
    d = {r['dt']: (r['id'], r['kg']) for r in rows}
    result = []
    for day in range(1, days+1):
        dt = f'{year}-{month:02d}-{day:02d}'
        cid, kg = d.get(dt, (None, 0))
        result.append({'id': cid, 'dt': dt, 'kg': kg})
    return result

def db_year_data(tid, year):
    result = []
    for m in range(1, 13):
        days = calendar.monthrange(year, m)[1]
        start, end = f'{year}-{m:02d}-01', f'{year}-{m:02d}-{days:02d}'
        r = _q("SELECT COALESCE(SUM(kg),0) t FROM consumption WHERE tid=? AND dt BETWEEN ? AND ?",
               (tid, start, end), one=True)
        result.append({'month': m, 'kg': r['t'] if r else 0})
    return result

def db_all_months():
    rows = _q("SELECT DISTINCT substr(dt,1,7) m FROM consumption ORDER BY m DESC", many=True)
    return [r['m'] for r in rows]

def db_tenant_month_totals(year, month):
    """Total kg per tenant for a given month (includes 0 for tenants with no data)."""
    start = f"{year}-{month:02d}-01"; end = f"{year}-{month:02d}-31"
    return _q(
        "SELECT t.id, t.name, COALESCE(SUM(c.kg),0) total "
        "FROM tenants t LEFT JOIN consumption c ON c.tid=t.id AND c.dt BETWEEN ? AND ? "
        "GROUP BY t.id ORDER BY total DESC",
        (start, end), many=True)

def db_monthly_totals(limit=12):
    """Total kg across all tenants per calendar month, chronological order."""
    rows = _q(
        "SELECT substr(dt,1,7) m, SUM(kg) total FROM consumption WHERE kg>0 "
        "GROUP BY m ORDER BY m DESC LIMIT ?",
        (limit,), many=True)
    return list(reversed([(r['m'], float(r['total'])) for r in rows]))

# ── Bills ─────────────────────────────────────────────────────────────
def db_save_bill(tid, label, ps, pe, kg, rate, gross, vatable, vat, wht, total):
    return _q("INSERT INTO bills(tid,label,p_start,p_end,kg,rate,gross,vatable,vat,wht,total) VALUES(?,?,?,?,?,?,?,?,?,?,?)",
              (tid, label, ps, pe, kg, rate, gross, vatable, vat, wht, total), rid=True)

def db_bills(tid=None):
    if tid:
        return _q("SELECT b.*,t.name tn FROM bills b JOIN tenants t ON t.id=b.tid WHERE b.tid=? ORDER BY b.ts DESC", (tid,), many=True)
    return _q("SELECT b.*,t.name tn FROM bills b JOIN tenants t ON t.id=b.tid ORDER BY b.ts DESC", many=True)

# ═══════════════════════════ BILLING MATH ═══════════════════════════

def calc_billing(rate, kg, vat_on, vat_pct, wht_on, wht_pct):
    gross = rate * kg
    vatable = gross
    vat_amt = vatable * vat_pct / 100 if vat_on else 0.0
    wht_amt = vatable * wht_pct / 100 if wht_on else 0.0
    total_due = vatable + vat_amt - wht_amt
    return gross, vatable, vat_amt, wht_amt, total_due

# ═══════════════════════════ PDF GENERATION ══════════════════════════

def generate_pdf(tenant, year, month, day_data, out_path, banks=None):
    if not PDF_OK:
        return False, "reportlab not installed.\nRun: pip install reportlab"

    co        = get_setting('company_name', 'West to East Hauling Services')
    addr      = get_setting('company_address', '')
    phone     = get_setting('company_phone', '')
    banks     = banks if banks is not None else db_banks()
    month_lbl = datetime(year, month, 1).strftime('%B %Y')
    abbr      = datetime(year, month, 1).strftime('%b').upper()
    rate      = tenant['rate']
    total_kg  = sum(d['kg'] for d in day_data)
    gross, vatable, vat_amt, wht_amt, total_due = calc_billing(
        rate, total_kg, tenant['vat_on'], tenant['vat_pct'],
        tenant['wht_on'], tenant['wht_pct'])

    # Page geometry
    LM = RM = 1.2*cm
    TM = BM = 1.0*cm
    PAGE_W, PAGE_H = A4
    TW      = PAGE_W - LM - RM   # usable width
    AVAIL_H = PAGE_H - TM - BM   # usable height (full page minus margins)

    doc = SimpleDocTemplate(out_path, pagesize=A4,
                            topMargin=TM, bottomMargin=BM,
                            leftMargin=LM, rightMargin=RM)

    S = getSampleStyleSheet()
    def sty(name, **kw):
        return ParagraphStyle(name, parent=S['Normal'], spaceBefore=0, **kw)

    co_sty  = sty('co',  fontSize=12, fontName='Helvetica-Bold', alignment=TA_CENTER, spaceAfter=1)
    sub_sty = sty('sub', fontSize=9,  alignment=TA_CENTER, spaceAfter=1)
    soa_sty = sty('soa', fontSize=10, fontName='Helvetica-Bold', alignment=TA_CENTER, spaceAfter=0)
    lbl_sty = sty('lbl', fontSize=9,  alignment=TA_LEFT, spaceAfter=1)

    elems = []

    # ── Company header ──
    elems.append(Paragraph(co.upper(), co_sty))
    if addr:  elems.append(Paragraph(addr,  sub_sty))
    if phone: elems.append(Paragraph(phone, sub_sty))
    elems.append(Paragraph('<u>Statement of Account</u>', soa_sty))
    elems.append(Spacer(1, 3*mm))

    # ── Tenant info ──
    elems.append(Paragraph(f"<b>Tenant:</b> {tenant['name']}", lbl_sty))
    elems.append(Paragraph(f"<b>Type:</b> {tenant['type'] or '—'}", lbl_sty))
    elems.append(Paragraph(f"<b>Billing Period:</b> {month_lbl}", lbl_sty))
    elems.append(Spacer(1, 3*mm))

    # ── Payment Options ──
    if banks:
        elems.append(Paragraph('<b>Payment Options:</b>', lbl_sty))
        elems.append(Spacer(1, 1*mm))
        bd = [['Bank', 'Account Name', 'Account Number']]
        for b in banks:
            bd.append([b['bank'], b['acct_name'], b['acct_num']])
        bt = Table(bd, colWidths=[TW*0.22, TW*0.48, TW*0.30])
        bt.setStyle(TableStyle([
            ('BACKGROUND',    (0,0), (-1,0),  RC.HexColor('#D9E1F2')),
            ('FONTNAME',      (0,0), (-1,0),  'Helvetica-Bold'),
            ('FONTSIZE',      (0,0), (-1,-1),  8),
            ('TOPPADDING',    (0,0), (-1,-1),  2),
            ('BOTTOMPADDING', (0,0), (-1,-1),  2),
            ('LEFTPADDING',   (0,0), (-1,-1),  4),
            ('RIGHTPADDING',  (0,0), (-1,-1),  4),
            ('ALIGN',         (0,0), (-1,-1),  'LEFT'),
            ('GRID',          (0,0), (-1,-1),  0.3, RC.grey),
        ]))
        elems.append(bt)
        elems.append(Spacer(1, 3*mm))

    # ── Daily consumption table ──
    HDR_BLU  = RC.HexColor('#4472C4')
    ALT_GREY = RC.HexColor('#EEF1F8')
    SUM_BLU  = RC.HexColor('#D9E1F2')
    TOT_BLU  = RC.HexColor('#C5D0EA')
    CW = [TW*0.26, TW*0.18, TW*0.26, TW*0.30]

    tbl_rows = [['Date', 'Kilos', 'PHP per unit', 'Total PHP']]
    for d in day_data:
        day_n = int(d['dt'][-2:])
        ks    = f"{d['kg']:.0f}" if d['kg'] else ''
        ts    = f"{d['kg']*rate:,.2f}" if d['kg'] else '0.00'
        tbl_rows.append([f"{day_n:02d}-{abbr}", ks, f"{rate:.2f}", ts])

    n_data    = len(day_data)
    sum_start = n_data + 1
    tbl_rows.append(['VATABLE SALES', f"{total_kg:.0f}", f"{rate:.2f}", f"{vatable:,.2f}"])
    if tenant['vat_on']:
        tbl_rows.append(['ADD: VAT', '', '', f"{vat_amt:,.2f}"])
    if tenant['wht_on']:
        tbl_rows.append(['LESS: WITHHOLDING TAX', '', '', f"{wht_amt:,.2f}"])
    tbl_rows.append(['TOTAL AMOUNT DUE', '', '', f"{total_due:,.2f}"])
    last = len(tbl_rows) - 1

    # Distribute remaining vertical space evenly across all table rows
    # Fixed-content estimate: header block ~130pt + bank table rows ~14pt each
    fixed_est   = 130 + (1 + len(banks)) * 14 if banks else 130
    tbl_avail   = AVAIL_H - fixed_est
    rh          = max(13, int(tbl_avail / len(tbl_rows)))

    ts_cmds = [
        ('BACKGROUND',    (0,0),  (-1,0),  HDR_BLU),
        ('TEXTCOLOR',     (0,0),  (-1,0),  RC.white),
        ('FONTNAME',      (0,0),  (-1,0),  'Helvetica-Bold'),
        ('FONTSIZE',      (0,0),  (-1,-1),  9),
        ('ALIGN',         (0,0),  (0,-1),  'LEFT'),
        ('ALIGN',         (1,0),  (-1,-1), 'RIGHT'),
        ('VALIGN',        (0,0),  (-1,-1), 'MIDDLE'),
        ('TOPPADDING',    (0,0),  (-1,-1),  2),
        ('BOTTOMPADDING', (0,0),  (-1,-1),  2),
        ('LEFTPADDING',   (0,0),  (-1,-1),  5),
        ('RIGHTPADDING',  (0,0),  (-1,-1),  5),
        ('GRID',          (0,0),  (-1,-1),  0.3, RC.grey),
        ('LINEABOVE',     (0,sum_start), (-1,sum_start), 1.0, RC.black),
        ('BACKGROUND',    (0,sum_start), (-1,sum_start), SUM_BLU),
        ('FONTNAME',      (0,sum_start), (-1,sum_start), 'Helvetica-Bold'),
        ('BACKGROUND',    (0,last), (-1,last), TOT_BLU),
        ('FONTNAME',      (0,last), (-1,last), 'Helvetica-Bold'),
        ('FONTSIZE',      (0,last), (-1,last), 10),
    ]
    for ri in range(1, sum_start):
        ts_cmds.append(('BACKGROUND', (0,ri), (-1,ri),
                         ALT_GREY if ri % 2 == 0 else RC.white))

    tbl = Table(tbl_rows, colWidths=CW, rowHeights=[rh]*len(tbl_rows))
    tbl.setStyle(TableStyle(ts_cmds))
    elems.append(tbl)

    # KeepInFrame guarantees everything stays on one page;
    # mode='shrink' scales content down only if it still overflows after row sizing.
    doc.build([KeepInFrame(TW, AVAIL_H, elems, mode='shrink')])
    return True, out_path

# ═══════════════════════════ EXCEL EXPORT ════════════════════════════

def export_month_excel(tenant, year, month, day_data, out_path):
    if not EXCEL_OK: return False, "pip install openpyxl"
    wb = Workbook(); ws = wb.active
    ws.title = f"{datetime(year,month,1).strftime('%b %Y')}"
    thin = Side(style='thin'); bdr = Border(left=thin,right=thin,top=thin,bottom=thin)
    hfill = PatternFill('solid', fgColor='4472C4')
    hfont = Font(bold=True, color='FFFFFF')
    rate = tenant['rate']
    abbr = datetime(year,month,1).strftime('%b').upper()

    ws.merge_cells('A1:D1'); ws['A1'] = get_setting('company_name','')
    ws['A1'].font = Font(bold=True, size=13); ws['A1'].alignment = Alignment(horizontal='center')
    ws.merge_cells('A2:D2')
    ws['A2'] = f"Statement of Account — {datetime(year,month,1).strftime('%B %Y')}"
    ws['A2'].alignment = Alignment(horizontal='center')
    ws.merge_cells('A3:D3')
    ws['A3'] = f"Tenant: {tenant['name']}  |  Type: {tenant['type']}"
    ws['A3'].alignment = Alignment(horizontal='center')

    headers = ['Date','Kilos','PHP per unit','Total PHP']
    for ci, h in enumerate(headers,1):
        cell = ws.cell(5,ci,h); cell.font=hfont; cell.fill=hfill
        cell.alignment=Alignment(horizontal='center'); cell.border=bdr

    total_kg = 0
    for ri, d in enumerate(day_data, 6):
        day_n = int(d['dt'][-2:])
        dl = f"{day_n:02d}-{abbr}"
        kg = d['kg']; total_kg += kg
        row_vals = [dl, kg if kg else '', rate, kg*rate if kg else 0]
        for ci, v in enumerate(row_vals,1):
            c = ws.cell(ri,ci,v); c.border=bdr
            if ci in (2,3,4): c.number_format='#,##0.00'; c.alignment=Alignment(horizontal='right')
        if ri % 2 == 0:
            for ci in range(1,5):
                ws.cell(ri,ci).fill = PatternFill('solid', fgColor='EEF1F8')

    gross, vatable, vat_amt, wht_amt, total_due = calc_billing(
        rate, total_kg, tenant['vat_on'], tenant['vat_pct'],
        tenant['wht_on'], tenant['wht_pct'])

    last_data = 5 + len(day_data)
    sumrows = [('VATABLE SALES', total_kg, rate, vatable)]
    if tenant['vat_on']:
        sumrows += [('ADD: VAT','','',vat_amt)]
    if tenant['wht_on']:
        sumrows += [('LESS: WITHHOLDING TAX','','',wht_amt)]
    sumrows.append(('TOTAL AMOUNT DUE','','',total_due))

    for si, (lbl,a,b,c_) in enumerate(sumrows, last_data+1):
        is_last = si == last_data+len(sumrows)
        ws.cell(si,1,lbl).font = Font(bold=True)
        if a != '': ws.cell(si,2,a).number_format='#,##0.00'
        if b != '': ws.cell(si,3,b).number_format='#,##0.00'
        cv = ws.cell(si,4,c_); cv.number_format='#,##0.00'; cv.font=Font(bold=True)
        fc = 'C5D0EA' if is_last else 'D9E1F2'
        for ci in range(1,5):
            ws.cell(si,ci).fill = PatternFill('solid',fgColor=fc)
            ws.cell(si,ci).border = bdr

    for col in ws.columns:
        ml = max((len(str(c.value or '')) for c in col), default=8)
        ws.column_dimensions[col[0].column_letter].width = min(ml+4, 28)
    wb.save(out_path); return True, out_path

def export_year_excel(tenant, year, year_data, out_path):
    if not EXCEL_OK: return False, "pip install openpyxl"
    wb = Workbook(); ws = wb.active
    ws.title = str(year)
    thin = Side(style='thin'); bdr = Border(left=thin,right=thin,top=thin,bottom=thin)
    hfill = PatternFill('solid',fgColor='4472C4'); hfont = Font(bold=True,color='FFFFFF')
    rate = tenant['rate']
    ws.merge_cells('A1:E1')
    ws['A1'] = f"{get_setting('company_name','')} — Year Summary {year} — {tenant['name']}"
    ws['A1'].font = Font(bold=True,size=12); ws['A1'].alignment = Alignment(horizontal='center')
    headers = ['Month','KG','Rate/KG','Subtotal','Total Due']
    for ci,h in enumerate(headers,1):
        c=ws.cell(3,ci,h); c.font=hfont; c.fill=hfill; c.border=bdr
        c.alignment=Alignment(horizontal='center')
    total_kg_y = 0
    for ri,d in enumerate(year_data,4):
        mn = datetime(year,d['month'],1).strftime('%B')
        kg = d['kg']; total_kg_y += kg
        g,_,_,_,td = calc_billing(rate,kg,tenant['vat_on'],tenant['vat_pct'],tenant['wht_on'],tenant['wht_pct'])
        vals=[mn,kg,rate,g,td]
        for ci,v in enumerate(vals,1):
            c=ws.cell(ri,ci,v); c.border=bdr
            if ci>1: c.number_format='#,##0.00'; c.alignment=Alignment(horizontal='right')
        if ri%2==0:
            for ci in range(1,6): ws.cell(ri,ci).fill=PatternFill('solid',fgColor='EEF1F8')
    for col in ws.columns:
        ml=max((len(str(c.value or '')) for c in col),default=8)
        ws.column_dimensions[col[0].column_letter].width=min(ml+4,22)
    wb.save(out_path); return True,out_path

# ═══════════════════════════ THEME ══════════════════════════════════

LIGHT = dict(sidebar='#1A237E', sidebar_h='#283593', sidebar_a='#3949AB',
             accent='#1565C0', bg='#F0F2F5', card='#FFFFFF',
             text='#212121', muted='#757575', border='#BDBDBD',
             green='#2E7D32', red='#C62828', orange='#E65100', purple='#6A1B9A',
             # semantic extras
             muted_btn='#E0E0E0', muted_btn_fg='#424242',
             input_bg='#FFFFFF',  input_fg='#212121',
             row_a='#FFFFFF',     row_b='#F5F7FF',
             row_kg_a='#E3F2FD', row_kg_b='#DDEEFF',
             footer_row='#EEF1F8', footer_bold='#D9E1F2', footer_total='#C5D0EA',
             edit_bg='#FFF8E1',   logo_bg='#E8EAF6',
             hover='#EEF2FF',
             badge_vat_bg='#E8F5E9', badge_vat_fg='#2E7D32',
             badge_wht_bg='#FFF3E0', badge_wht_fg='#E65100')

DARK  = dict(sidebar='#0F172A', sidebar_h='#1E293B', sidebar_a='#1E3A5F',
             accent='#3B82F6', bg='#0F172A', card='#1E293B',
             text='#E2E8F0', muted='#94A3B8', border='#334155',
             green='#22C55E', red='#EF4444', orange='#F97316', purple='#A855F7',
             # semantic extras
             muted_btn='#334155', muted_btn_fg='#CBD5E1',
             input_bg='#0F172A',  input_fg='#E2E8F0',
             row_a='#1E293B',     row_b='#162032',
             row_kg_a='#1E3A5F', row_kg_b='#1A3050',
             footer_row='#243047', footer_bold='#2D3E57', footer_total='#1E3A5F',
             edit_bg='#1E293B',   logo_bg='#334155',
             hover='#1E3A5F',
             badge_vat_bg='#14532D', badge_vat_fg='#86EFAC',
             badge_wht_bg='#431407', badge_wht_fg='#FDBA74')

C = dict(LIGHT)   # overwritten at startup by apply_theme()

def apply_theme():
    theme = get_setting('theme', 'light')
    C.update(DARK if theme == 'dark' else LIGHT)
FT = ('Segoe UI', 15, 'bold')
FL = ('Segoe UI', 10, 'bold')
FN = ('Segoe UI', 10)
FS = ('Segoe UI', 9)
FM = ('Consolas', 10)

def sbtn(parent, text, cmd, style='primary', **kw):
    bg = {'primary':C['accent'],'danger':C['red'],'success':C['green'],
          'muted':C['muted_btn'],'orange':C['orange']}.get(style, C['accent'])
    fg = '#FFFFFF' if style not in ('muted',) else C['muted_btn_fg']
    dfg = C['muted'] if style == 'muted' else '#90CAF9'
    dk = lambda h: '#{:02x}{:02x}{:02x}'.format(*[max(0,int(h.lstrip('#')[i:i+2],16)-25) for i in(0,2,4)])
    b = tk.Button(parent, text=text, command=cmd, bg=bg, fg=fg, font=FN,
                  relief='flat', cursor='hand2', padx=10, pady=5,
                  disabledforeground=dfg, **kw)
    b.bind('<Enter>', lambda e: b.config(bg=dk(bg)))
    b.bind('<Leave>', lambda e: b.config(bg=bg))
    return b

def badge(parent, text, bg, fg='white'):
    f = tk.Frame(parent, bg=bg, padx=5, pady=1)
    f.pack(side='left', padx=(0,3))
    tk.Label(f, text=text, font=FS, bg=bg, fg=fg).pack()
    return f

# ═══════════════════════════ SCROLLABLE FRAME ════════════════════════

class ScrollableFrame(tk.Frame):
    def __init__(self, parent, **kw):
        bg = kw.pop('bg', C['bg'])
        super().__init__(parent, bg=bg)
        self.canvas = tk.Canvas(self, bg=bg, highlightthickness=0)
        sb = ttk.Scrollbar(self, orient='vertical', command=self.canvas.yview)
        self.inner = tk.Frame(self.canvas, bg=bg)
        self.inner.bind('<Configure>', lambda e: self.canvas.configure(
            scrollregion=self.canvas.bbox('all')))
        self._win = self.canvas.create_window((0,0), window=self.inner, anchor='nw')
        self.canvas.configure(yscrollcommand=sb.set)
        sb.pack(side='right', fill='y')
        self.canvas.pack(side='left', fill='both', expand=True)
        self.canvas.bind('<Configure>', lambda e: self.canvas.itemconfig(self._win, width=e.width))

    def activate_scroll(self):
        self.canvas.bind_all('<MouseWheel>',
            lambda e: self.canvas.yview_scroll(-1*(e.delta//120),'units'))

# ═══════════════════════════ TENANT CARD ════════════════════════════

_LOGO_CACHE = {}

def _get_cached_logo(path, size=(50, 50)):
    """Return a cached, pre-resized PhotoImage for a tenant logo so repeated
    page rebuilds don't re-read/re-resize the same file from disk every time."""
    try:
        mtime = os.path.getmtime(path)
    except OSError:
        return None
    key = (path, mtime, size)
    img = _LOGO_CACHE.get(key)
    if img is not None:
        return img
    if PIL_OK:
        img = ImageTk.PhotoImage(Image.open(path).resize(size, Image.LANCZOS))
    else:
        img = tk.PhotoImage(file=path)
    _LOGO_CACHE[key] = img
    return img

class TenantCard(tk.Frame):
    def __init__(self, parent, tenant, on_click, select_var=None):
        super().__init__(parent, bg=C['card'], width=270, height=155,
                         highlightbackground=C['border'], highlightthickness=1,
                         cursor='hand2')
        self.pack_propagate(False)
        self.tenant = tenant
        self.on_click = on_click
        self._img_ref = None
        self._build()
        for w in self._all_children(self):
            w.bind('<Button-1>', self._click)
        self.bind('<Button-1>', self._click)
        self.bind('<Enter>', lambda e: self.configure(highlightbackground=C['accent']))
        self.bind('<Leave>', lambda e: self.configure(highlightbackground=C['border']))
        if select_var is not None:
            self._setup_select(select_var)

    def _setup_select(self, sv):
        cb = tk.Checkbutton(self, variable=sv, bg=C['card'],
                            activebackground=C['card'], relief='flat', cursor='hand2')
        cb.place(relx=1.0, x=-6, y=4, anchor='ne')
        def _upd(*a):
            sel = sv.get()
            self.configure(highlightbackground=C['accent'] if sel else C['border'],
                           highlightthickness=2 if sel else 1)
        sv.trace_add('write', _upd)
        _upd()
        self.bind('<Enter>', lambda e: None)
        self.bind('<Leave>', lambda e: None)

    def _all_children(self, widget):
        children = widget.winfo_children()
        for child in children:
            children += self._all_children(child)
        return children

    def _click(self, e=None): self.on_click(self.tenant['id'])

    def _build(self):
        t = self.tenant
        status_color = C['green'] if t['status'] == 'active' else C['muted']
        tk.Frame(self, bg=status_color, height=4).pack(fill='x')
        body = tk.Frame(self, bg=C['card'], padx=12, pady=10)
        body.pack(fill='both', expand=True)
        top = tk.Frame(body, bg=C['card']); top.pack(fill='x')

        lf = tk.Frame(top, bg=C['logo_bg'], width=50, height=50)
        lf.pack(side='left', padx=(0,10)); lf.pack_propagate(False)
        loaded = False
        if t.get('logo_path') and os.path.exists(t['logo_path']):
            try:
                self._img_ref = _get_cached_logo(t['logo_path'])
                if self._img_ref:
                    tk.Label(lf, image=self._img_ref, bg='#E8EAF6').pack(expand=True)
                    loaded = True
            except: pass
        if not loaded:
            init = t['name'][0].upper() if t['name'] else '?'
            tk.Label(lf, text=init, font=('Segoe UI',20,'bold'),
                     bg=C['accent'], fg='white').pack(fill='both', expand=True)

        info = tk.Frame(top, bg=C['card']); info.pack(side='left', fill='both', expand=True)
        tk.Label(info, text=t['name'], font=FL, bg=C['card'], fg=C['text'],
                 anchor='w', wraplength=170).pack(anchor='w')
        tk.Label(info, text=t['type'] or 'No type set', font=FS,
                 bg=C['card'], fg=C['muted'], anchor='w').pack(anchor='w')
        tk.Label(body, text=f"₱{t['rate']:,.4f} / kg",
                 font=('Segoe UI',11,'bold'), bg=C['card'], fg=C['accent']).pack(anchor='w', pady=(6,4))
        br = tk.Frame(body, bg=C['card']); br.pack(anchor='w')
        badge(br, t['status'].upper(), C['green'] if t['status']=='active' else '#9E9E9E')
        if t.get('vat_on'): badge(br, 'VAT 12%', C['accent'])
        if t.get('wht_on'): badge(br, f"WHT {t['wht_pct']}%", C['orange'])

# ═══════════════════════════ TENANT DIALOG ══════════════════════════

class TenantDialog(tk.Toplevel):
    def __init__(self, parent, on_save, tenant=None):
        super().__init__(parent)
        self.on_save = on_save
        self.tenant  = tenant
        self.title('Edit Tenant' if tenant else 'Add Tenant')
        self.resizable(False, False)
        self.grab_set()
        self.configure(bg=C['bg'])
        self._logo_path = tenant['logo_path'] if tenant else ''
        self._build()
        if tenant: self._load(tenant)
        self.update_idletasks()
        pw, ph = parent.winfo_width(), parent.winfo_height()
        px, py = parent.winfo_rootx(), parent.winfo_rooty()
        w, h = self.winfo_width(), self.winfo_height()
        self.geometry(f'{w}x{h}+{px+(pw-w)//2}+{py+(ph-h)//2}')

    def _build(self):
        tk.Frame(self, bg=C['accent'], height=50).pack(fill='x')
        hdr = tk.Frame(self, bg=C['accent'])
        hdr.place(x=0, y=0, relwidth=1, height=50)
        tk.Label(hdr, text='Tenant Information', font=FT,
                 bg=C['accent'], fg='white').pack(side='left', padx=20, pady=10)

        body = tk.Frame(self, bg=C['bg'], padx=22, pady=14)
        body.pack(fill='both', expand=True)

        lrow = tk.Frame(body, bg=C['bg']); lrow.grid(row=0,column=0,columnspan=2,sticky='w',pady=(4,8))
        tk.Label(lrow, text='Logo (optional):', font=FL, bg=C['bg']).pack(side='left')
        self.logo_lbl = tk.Label(lrow, text='No logo selected', font=FS, bg=C['bg'], fg=C['muted'])
        self.logo_lbl.pack(side='left', padx=8)
        sbtn(lrow, 'Browse…', self._browse_logo, style='muted').pack(side='left')
        sbtn(lrow, 'Clear', self._clear_logo, style='muted').pack(side='left', padx=4)

        def lbl_entry(label, var, row, width=34, req=False):
            mark = ' *' if req else ''
            tk.Label(body, text=label+mark, font=FL, bg=C['bg'],
                     fg=C['text']).grid(row=row,column=0,sticky='w',pady=(6,1))
            e = tk.Entry(body, textvariable=var, font=FN, width=width, relief='solid', bd=1,
                         bg=C['input_bg'], fg=C['input_fg'], insertbackground=C['input_fg'])
            e.grid(row=row+1, column=0, columnspan=2, sticky='ew', pady=(0,4))
            return e

        self.v_name = tk.StringVar()
        self.v_type = tk.StringVar()
        self.v_rate = tk.StringVar(value='0')
        lbl_entry('Tenant Name', self.v_name, 1, req=True)
        lbl_entry('Type (e.g. Food Waste)', self.v_type, 3)
        lbl_entry('PHP per Unit / KG', self.v_rate, 5, req=True)

        tk.Frame(body, height=1, bg=C['border']).grid(row=7,column=0,columnspan=2,sticky='ew',pady=10)

        self.v_vat = tk.BooleanVar()
        self.v_vat_pct = tk.StringVar(value='12')
        vrow = tk.Frame(body, bg=C['bg']); vrow.grid(row=8,column=0,columnspan=2,sticky='w')
        tk.Checkbutton(vrow, text='Enable VAT', variable=self.v_vat, font=FL, bg=C['bg'],
                       fg=C['text'], activebackground=C['bg'], selectcolor=C['input_bg'],
                       command=self._tv).pack(side='left')
        tk.Label(vrow, text='  VAT %:', font=FN, bg=C['bg'], fg=C['text']).pack(side='left')
        self.vat_e = tk.Entry(vrow, textvariable=self.v_vat_pct, width=7, font=FN, relief='solid', bd=1,
                              bg=C['input_bg'], fg=C['input_fg'], insertbackground=C['input_fg'])
        self.vat_e.pack(side='left', padx=4)

        self.v_wht = tk.BooleanVar()
        self.v_wht_pct = tk.StringVar(value='2')
        wrow = tk.Frame(body, bg=C['bg']); wrow.grid(row=9,column=0,columnspan=2,sticky='w',pady=(6,0))
        tk.Checkbutton(wrow, text='Enable Withholding Tax', variable=self.v_wht, font=FL, bg=C['bg'],
                       fg=C['text'], activebackground=C['bg'], selectcolor=C['input_bg'],
                       command=self._tw).pack(side='left')
        tk.Label(wrow, text='  WHT %:', font=FN, bg=C['bg'], fg=C['text']).pack(side='left')
        self.wht_e = tk.Entry(wrow, textvariable=self.v_wht_pct, width=7, font=FN, relief='solid', bd=1,
                              bg=C['input_bg'], fg=C['input_fg'], insertbackground=C['input_fg'])
        self.wht_e.pack(side='left', padx=4)

        tk.Frame(body, height=1, bg=C['border']).grid(row=10,column=0,columnspan=2,sticky='ew',pady=10)

        self.v_status = tk.StringVar(value='active')
        srow = tk.Frame(body, bg=C['bg']); srow.grid(row=11,column=0,columnspan=2,sticky='w')
        tk.Label(srow, text='Status:', font=FL, bg=C['bg'], fg=C['text']).pack(side='left')
        for val, lbl in [('active','Active'), ('inactive','Inactive')]:
            tk.Radiobutton(srow, text=lbl, variable=self.v_status, value=val,
                           font=FN, bg=C['bg'], fg=C['text'], activebackground=C['bg'],
                           selectcolor=C['input_bg']).pack(side='left', padx=6)

        tk.Label(body, text='Notes (optional)', font=FL, bg=C['bg'],
                 fg=C['text']).grid(row=12,column=0,sticky='w',pady=(10,2))
        self.v_notes = tk.Text(body, height=3, font=FN, relief='solid', bd=1, width=46,
                               bg=C['input_bg'], fg=C['input_fg'],
                               insertbackground=C['input_fg'])
        self.v_notes.grid(row=13, column=0, columnspan=2, sticky='ew')

        brow = tk.Frame(self, bg=C['bg'], padx=22, pady=12)
        brow.pack(fill='x')
        sbtn(brow, 'Cancel', self.destroy, style='muted').pack(side='right', padx=4)
        sbtn(brow, 'Save Tenant', self._save).pack(side='right')
        self._tv(); self._tw()

    def _browse_logo(self):
        p = filedialog.askopenfilename(
            title='Select Logo Image',
            filetypes=[('Images','*.png *.jpg *.jpeg *.gif *.bmp'),('All','*.*')])
        if p:
            self._logo_path = p
            self.logo_lbl.config(text=os.path.basename(p), fg=C['text'])

    def _clear_logo(self):
        self._logo_path = ''
        self.logo_lbl.config(text='No logo selected', fg=C['muted'])

    def _tv(self): self.vat_e.config(state='normal' if self.v_vat.get() else 'disabled')
    def _tw(self): self.wht_e.config(state='normal' if self.v_wht.get() else 'disabled')

    def _load(self, t):
        self.v_name.set(t['name']); self.v_type.set(t['type'] or '')
        self.v_rate.set(str(t['rate']))
        self.v_vat.set(bool(t['vat_on'])); self.v_vat_pct.set(str(t['vat_pct']))
        self.v_wht.set(bool(t['wht_on'])); self.v_wht_pct.set(str(t['wht_pct']))
        self.v_status.set(t['status'] or 'active')
        self.v_notes.insert('1.0', t['notes'] or '')
        if t['logo_path']: self.logo_lbl.config(text=os.path.basename(t['logo_path']), fg=C['text'])
        self._tv(); self._tw()

    def _save(self):
        name  = self.v_name.get().strip()
        rate_s = self.v_rate.get().strip()
        if not name:
            messagebox.showwarning('Required', 'Tenant Name is required.', parent=self); return
        if not rate_s:
            messagebox.showwarning('Required', 'PHP per Unit / KG is required.', parent=self); return
        try:
            rate    = float(rate_s)
            vat_pct = float(self.v_vat_pct.get() or 12)
            wht_pct = float(self.v_wht_pct.get() or 2)
        except ValueError:
            messagebox.showwarning('Invalid', 'Rate, VAT %, and WHT % must be numbers.', parent=self); return
        tid = self.tenant['id'] if self.tenant else None
        if not tid and _q("SELECT id FROM tenants WHERE name=?", (name,), one=True):
            messagebox.showwarning('Duplicate', f'Tenant "{name}" already exists.', parent=self); return
        db_save_tenant(tid, name, self.v_type.get().strip(), self._logo_path,
                       rate, self.v_vat.get(), vat_pct, self.v_wht.get(), wht_pct,
                       self.v_status.get(), self.v_notes.get('1.0','end').strip())
        self.on_save(); self.destroy()

class BatchExportDialog(tk.Toplevel):
    """Generate one PDF bill per tenant for a chosen period and bundle them into a zip."""
    _MONTHS = ['January','February','March','April','May','June',
               'July','August','September','October','November','December']

    def __init__(self, parent, app):
        super().__init__(parent)
        self.app = app
        self.title('Batch Export Bills')
        self.resizable(False, False)
        self.grab_set()
        self.configure(bg=C['bg'])
        self._body = tk.Frame(self, bg=C['bg'])
        self._build_header()
        self._body.pack(fill='both', expand=True)
        self._build_form()
        self.update_idletasks()
        pw, ph = parent.winfo_width(), parent.winfo_height()
        px, py = parent.winfo_rootx(), parent.winfo_rooty()
        w, h = self.winfo_width(), self.winfo_height()
        self.geometry(f'{w}x{h}+{px+(pw-w)//2}+{py+(ph-h)//2}')

    def _build_header(self):
        tk.Frame(self, bg=C['accent'], height=50).pack(fill='x')
        hdr = tk.Frame(self, bg=C['accent'])
        hdr.place(x=0, y=0, relwidth=1, height=50)
        tk.Label(hdr, text='Batch Export Bills', font=FT,
                 bg=C['accent'], fg='white').pack(side='left', padx=20, pady=10)

    def _build_form(self):
        for w in self._body.winfo_children(): w.destroy()
        self._body.config(padx=24, pady=20)
        now = datetime.now()

        tk.Label(self._body, bg=C['bg'], fg=C['muted'], font=FN, justify='left',
                 text='Generates a PDF bill for every tenant for the selected\n'
                      'period, then bundles them all into a single zip file.'
                 ).pack(anchor='w', pady=(0,16))

        pr = tk.Frame(self._body, bg=C['bg']); pr.pack(fill='x', pady=(0,20))
        tk.Label(pr, text='Period:', font=FL, bg=C['bg'], width=8, anchor='w').pack(side='left')
        self.v_month = tk.StringVar(value=self._MONTHS[now.month - 1])
        self.v_year  = tk.StringVar(value=str(now.year))
        ttk.Combobox(pr, textvariable=self.v_month, values=self._MONTHS,
                     state='readonly', width=14, font=FN).pack(side='left', padx=(0,8))
        years = [str(y) for y in range(now.year - 5, now.year + 4)]
        ttk.Combobox(pr, textvariable=self.v_year, values=years,
                     state='readonly', width=8, font=FN).pack(side='left')

        br = tk.Frame(self._body, bg=C['bg']); br.pack(fill='x')
        sbtn(br, 'Cancel', self.destroy, style='muted').pack(side='right', padx=4)
        sbtn(br, 'Export…', self._choose_path, style='primary').pack(side='right')

    def _choose_path(self):
        if not PDF_OK:
            messagebox.showerror('Missing', 'Run: pip install reportlab', parent=self); return
        month = self._MONTHS.index(self.v_month.get()) + 1
        year  = int(self.v_year.get())
        month_lbl = f'{self.v_month.get()} {year}'
        path = filedialog.asksaveasfilename(
            title='Save Batch Export As', defaultextension='.zip',
            initialfile=f'Bills - {month_lbl}.zip',
            filetypes=[('Zip files', '*.zip')], parent=self)
        if not path:
            return
        self._show_progress()
        threading.Thread(target=self._run_export, args=(month, year, month_lbl, path), daemon=True).start()

    def _show_progress(self):
        for w in self._body.winfo_children(): w.destroy()
        self._body.config(padx=30, pady=30)
        tk.Label(self._body, text='Generating bills, please wait…', font=FN,
                 bg=C['bg'], fg=C['text']).pack(pady=(6,14))
        pb = ttk.Progressbar(self._body, mode='indeterminate', length=260)
        pb.pack(pady=(0,6))
        pb.start(12)
        self.protocol('WM_DELETE_WINDOW', lambda: None)  # block closing mid-run

    def _run_export(self, month, year, month_lbl, out_path):
        tenants  = [dict(t) for t in db_tenants()]
        tmp_dir  = tempfile.mkdtemp(prefix='batch_bills_')
        days     = calendar.monthrange(year, month)[1]
        ps, pe   = f'{year}-{month:02d}-01', f'{year}-{month:02d}-{days:02d}'
        generated, failed = [], []

        for t in tenants:
            try:
                data     = db_month_data(t['id'], year, month)
                total_kg = sum(d['kg'] for d in data)
                safe_name = re.sub(r'\s+', ' ', re.sub(r'[\\/:*?"<>|\x00-\x1f]', ' ', t['name'])).strip() \
                            or f"tenant_{t['id']}"
                fpath = os.path.join(tmp_dir, f"{month_lbl} - {safe_name}.pdf")
                ok, msg = generate_pdf(t, year, month, data, fpath)
                if not ok:
                    failed.append((t['name'], msg)); continue
                generated.append(fpath)
                gross, vatable, vat_amt, wht_amt, total_due = calc_billing(
                    t['rate'], total_kg, t['vat_on'], t['vat_pct'], t['wht_on'], t['wht_pct'])
                db_save_bill(t['id'], month_lbl, ps, pe, total_kg, t['rate'],
                             gross, vatable, vat_amt, wht_amt, total_due)
            except Exception as ex:
                failed.append((t['name'], str(ex)))

        try:
            with zipfile.ZipFile(out_path, 'w', zipfile.ZIP_DEFLATED) as zf:
                for fpath in generated:
                    zf.write(fpath, arcname=os.path.basename(fpath))
        except Exception as ex:
            failed.append(('ZIP file', str(ex)))

        for fpath in generated:
            try: os.remove(fpath)
            except Exception: pass
        try: os.rmdir(tmp_dir)
        except Exception: pass

        self.after(0, self._finish, len(generated), failed, out_path)

    def _finish(self, n_ok, failed, out_path):
        parent = self.master
        self.destroy()
        if failed:
            detail = '\n'.join(f'- {name}: {err}' for name, err in failed[:10])
            messagebox.showwarning('Batch Export Finished',
                f'Generated {n_ok} bill(s).\n\n{len(failed)} failed:\n{detail}', parent=parent)
        else:
            messagebox.showinfo('Batch Export Complete',
                f'Generated {n_ok} bill(s).\n\nSaved to:\n{out_path}', parent=parent)
        self.app.refresh_dash()

# ═══════════════════════════ PAGES ══════════════════════════════════

class BasePage(tk.Frame):
    def __init__(self, parent, app):
        super().__init__(parent, bg=C['bg'])
        self.app = app
        self._dirty = True

    def mark_dirty(self):
        self._dirty = True

    def refresh(self): pass

    def _refresh_if_dirty(self):
        if self._dirty:
            self.refresh()
            self._dirty = False

# ── Dashboard ─────────────────────────────────────────────────────────

class DashboardPage(BasePage):
    def __init__(self, parent, app):
        super().__init__(parent, app)
        now = datetime.now()
        self._year  = now.year
        self._month = now.month
        self._figs  = []

        # ── static filter bar (never destroyed) ──
        self._bar = tk.Frame(self, bg=C['bg'])
        self._bar.pack(fill='x', padx=24, pady=(18,0))
        self._build_filter_bar()

        self._sf = ScrollableFrame(self, bg=C['bg'])
        self._sf.pack(fill='both', expand=True)

    def _build_filter_bar(self):
        for w in self._bar.winfo_children(): w.destroy()
        tk.Label(self._bar, text='Dashboard', font=FT,
                 bg=C['bg'], fg=C['text']).pack(side='left')

        # month selector
        MONTHS = ['January','February','March','April','May','June',
                  'July','August','September','October','November','December']
        self._mv = tk.StringVar(value=MONTHS[self._month - 1])
        om = tk.OptionMenu(self._bar, self._mv, *MONTHS)
        om.config(font=FN, bg=C['card'], fg=C['text'], relief='flat',
                  highlightthickness=1, highlightbackground=C['border'],
                  activebackground=C['accent'], activeforeground='white',
                  cursor='hand2', padx=8)
        om['menu'].config(font=FN, bg=C['card'], fg=C['text'])
        om.pack(side='right', padx=(6,0))
        tk.Label(self._bar, text='Month:', font=FN,
                 bg=C['bg'], fg=C['muted']).pack(side='right', padx=(16,2))

        # year selector — last 5 years
        cur_year = datetime.now().year
        years = [str(y) for y in range(cur_year, cur_year - 5, -1)]
        self._yv = tk.StringVar(value=str(self._year))
        oy = tk.OptionMenu(self._bar, self._yv, *years)
        oy.config(font=FN, bg=C['card'], fg=C['text'], relief='flat',
                  highlightthickness=1, highlightbackground=C['border'],
                  activebackground=C['accent'], activeforeground='white',
                  cursor='hand2', padx=8)
        oy['menu'].config(font=FN, bg=C['card'], fg=C['text'])
        oy.pack(side='right', padx=(6,0))
        tk.Label(self._bar, text='Year:', font=FN,
                 bg=C['bg'], fg=C['muted']).pack(side='right', padx=(16,2))

        def _apply(*_):
            self._month = MONTHS.index(self._mv.get()) + 1
            self._year  = int(self._yv.get())
            self.refresh()

        sbtn(self._bar, 'Apply', _apply, style='primary').pack(side='right', padx=(12,0))

    def refresh(self):
        for fig in self._figs:
            try: fig.clf()
            except: pass
        self._figs.clear()
        self._sf.activate_scroll()
        for w in self._sf.inner.winfo_children(): w.destroy()

        year, month = self._year, self._month
        month_lbl   = datetime(year, month, 1).strftime('%B %Y')
        si          = self._sf.inner

        # ── data (all DB reads done up front, before any widget creation) ──
        tenants      = db_tenants()
        n_tenants    = len(tenants)
        tm_totals    = db_tenant_month_totals(year, month) if n_tenants else []
        total_kg     = sum(float(r['total']) for r in tm_totals)
        top_t        = next((r for r in tm_totals if float(r['total']) > 0), None)
        monthly      = db_monthly_totals(6)
        with_data    = [r for r in tm_totals if float(r['total']) > 0]
        without_data = [r for r in tm_totals if float(r['total']) == 0]

        # ── summary cards (fast — no matplotlib) ──
        tk.Frame(si, bg=C['bg'], height=14).pack()
        cf = tk.Frame(si, bg=C['bg']); cf.pack(fill='x', padx=24, pady=(0,14))
        top_sub = (f"Top Tenant  •  {float(top_t['total']):,.0f} kg" if top_t else 'Top Tenant')
        for i, (val, sub, bg) in enumerate([
            (str(n_tenants),                  'Total Tenants',           C['accent']),
            (f"{total_kg:,.0f} kg",           f'Total Kilos — {month_lbl}', C['green']),
            (top_t['name'] if top_t else '—', top_sub,                   C['orange']),
        ]):
            f = tk.Frame(cf, bg=bg, padx=20, pady=16)
            f.grid(row=0, column=i, padx=(0 if i == 0 else 8, 0), sticky='ew')
            cf.columnconfigure(i, weight=1)
            tk.Label(f, text=val, font=('Segoe UI', 22, 'bold'),
                     bg=bg, fg='white', wraplength=230).pack()
            tk.Label(f, text=sub, font=FN, bg=bg, fg='white').pack(pady=(2,0))

        # ── missing data list (fast — no matplotlib) ──
        self._build_missing(si, without_data, n_tenants, month_lbl)

        # ── charts deferred so the page appears instantly ──
        if MPL_OK and n_tenants:
            # placeholder keeps layout stable while charts load
            ph = tk.Frame(si, bg=C['bg'], height=10); ph.pack()
            self.after(10, lambda: self._build_charts(
                si, ph, monthly, tm_totals, with_data, without_data, n_tenants, month_lbl))
        elif not MPL_OK:
            tk.Label(si,
                     text='Charts require matplotlib — run:  pip install matplotlib',
                     font=FN, bg=C['bg'], fg=C['muted']).pack(padx=24, anchor='w', pady=4)

    # ── Charts ────────────────────────────────────────────────────────

    def _build_charts(self, si, placeholder, monthly, tm_totals, with_data, without_data,
                      n_tenants, month_lbl):
        try: placeholder.destroy()
        except Exception: pass
        BG     = C['card']
        ACCENT = C['accent']
        GREEN  = C['green']
        PALETTE = [C['accent'], C['green'], C['red'], C['orange'], C['purple'],
                   '#00838F', '#AD1457', '#558B2F', '#4527A0', '#0277BD']

        mc = getattr(self, '_missing_card', None)
        pack_kw = dict(fill='x', padx=24, pady=(0,14))
        if mc and mc.winfo_exists():
            pack_kw['before'] = mc
        row = tk.Frame(si, bg=C['bg']); row.pack(**pack_kw)
        row.columnconfigure(0, weight=3)
        row.columnconfigure(1, weight=3)
        row.columnconfigure(2, weight=2)

        def chart_card(col, title):
            f = tk.Frame(row, bg=BG,
                         highlightbackground=C['border'], highlightthickness=1)
            f.grid(row=0, column=col, padx=(0, 8) if col < 2 else 0, sticky='nsew')
            tk.Label(f, text=title, font=FL, bg=BG,
                     fg=C['text']).pack(anchor='w', padx=12, pady=(10, 2))
            tk.Frame(f, height=1, bg=C['border']).pack(fill='x')
            return f

        # ── 1. Line chart: monthly kilos trend ──
        lc = chart_card(0, 'Monthly Kilos Trend')
        fig1 = Figure(figsize=(4.2, 2.8), dpi=88, facecolor=BG)
        ax1  = fig1.add_subplot(111, facecolor=BG)
        if monthly:
            xs     = list(range(len(monthly)))
            labels = [datetime.strptime(m[0], '%Y-%m').strftime('%b %y') for m in monthly]
            vals   = [m[1] for m in monthly]
            ax1.plot(xs, vals, color=ACCENT, lw=2.5, marker='o', markersize=5, zorder=3)
            ax1.fill_between(xs, vals, alpha=0.12, color=ACCENT)
            for x, v in zip(xs, vals):
                ax1.annotate(f'{v:,.0f}', (x, v), textcoords='offset points',
                             xytext=(0, 5), ha='center', fontsize=6.5, color=ACCENT)
            ax1.set_xticks(xs); ax1.set_xticklabels(labels, fontsize=7)
            ax1.tick_params(axis='y', labelsize=7)
            ax1.set_ylabel('kg', fontsize=8, color=C['muted'])
            ax1.yaxis.grid(True, color='#EEEEEE', zorder=0, linestyle='--', alpha=0.7)
        else:
            ax1.text(0.5, 0.5, 'No monthly data yet', ha='center', va='center',
                     transform=ax1.transAxes, color=C['muted'], fontsize=9)
        for sp in ['top', 'right']: ax1.spines[sp].set_visible(False)
        for sp in ['left', 'bottom']: ax1.spines[sp].set_color('#E0E0E0')
        fig1.tight_layout(pad=1.0)
        cv1 = FigureCanvasTkAgg(fig1, master=lc)
        cv1.draw(); cv1.get_tk_widget().pack(fill='both', expand=True, padx=6, pady=(4,10))
        self._figs.append(fig1)

        # ── 2. Bar chart: kilos per tenant this month ──
        bc = chart_card(1, f'Kilos per Tenant — {month_lbl}')
        fig2 = Figure(figsize=(4.2, 2.8), dpi=88, facecolor=BG)
        ax2  = fig2.add_subplot(111, facecolor=BG)
        bar_rows = [r for r in tm_totals if float(r['total']) > 0]
        if bar_rows:
            names = [(r['name'][:11] + '…' if len(r['name']) > 11 else r['name'])
                     for r in bar_rows]
            vals  = [float(r['total']) for r in bar_rows]
            clrs  = [PALETTE[i % len(PALETTE)] for i in range(len(names))]
            xs    = list(range(len(names)))
            bars  = ax2.bar(xs, vals, color=clrs, width=0.6, zorder=3)
            ax2.bar_label(bars, fmt='%.0f', fontsize=6.5, padding=2, color=C['text'])
            ax2.set_xticks(xs)
            ax2.set_xticklabels(names, rotation=28, ha='right', fontsize=7)
            ax2.tick_params(axis='y', labelsize=7)
            ax2.set_ylabel('kg', fontsize=8, color=C['muted'])
            ax2.yaxis.grid(True, color='#EEEEEE', zorder=0, linestyle='--', alpha=0.7)
        else:
            ax2.text(0.5, 0.5, 'No data this month', ha='center', va='center',
                     transform=ax2.transAxes, color=C['muted'], fontsize=9)
        for sp in ['top', 'right']: ax2.spines[sp].set_visible(False)
        for sp in ['left', 'bottom']: ax2.spines[sp].set_color('#E0E0E0')
        fig2.tight_layout(pad=1.0)
        cv2 = FigureCanvasTkAgg(fig2, master=bc)
        cv2.draw(); cv2.get_tk_widget().pack(fill='both', expand=True, padx=6, pady=(4,10))
        self._figs.append(fig2)

        # ── 3. Donut chart: data completion ──
        dc = chart_card(2, 'Data Completion')
        fig3 = Figure(figsize=(2.6, 2.6), dpi=88, facecolor=BG)
        ax3  = fig3.add_subplot(111, facecolor=BG)
        n_w  = len(with_data); n_wo = len(without_data)
        sizes  = [max(n_w, 0.001), max(n_wo, 0.001)]
        colors = [GREEN, '#BDBDBD']
        ax3.pie(sizes, colors=colors, startangle=90,
                wedgeprops=dict(width=0.48), counterclock=False)
        ax3.text(0,  0.08, f'{n_w}/{n_tenants}', ha='center', va='center',
                 fontsize=15, fontweight='bold', color=C['text'])
        ax3.text(0, -0.18, 'with data', ha='center', va='center',
                 fontsize=7.5, color=C['muted'])
        fig3.tight_layout(pad=0.3)
        cv3 = FigureCanvasTkAgg(fig3, master=dc)
        cv3.draw(); cv3.get_tk_widget().pack(fill='both', expand=True, padx=4, pady=(2,4))
        self._figs.append(fig3)
        leg = tk.Frame(dc, bg=BG); leg.pack(pady=(0,10))
        for clr, txt in [(GREEN, f'{n_w} have data'), ('#BDBDBD', f'{n_wo} no data')]:
            r = tk.Frame(leg, bg=BG); r.pack(anchor='w', padx=10)
            tk.Frame(r, bg=clr, width=10, height=10).pack(side='left', padx=(0,5), pady=1)
            tk.Label(r, text=txt, font=FS, bg=BG, fg=C['muted']).pack(side='left')

    # ── Missing data list ─────────────────────────────────────────────

    def _build_missing(self, si, without_data, n_tenants, month_lbl):
        mc = tk.Frame(si, bg=C['card'],
                      highlightbackground=C['border'], highlightthickness=1)
        mc.pack(fill='x', padx=24, pady=(0,20))
        self._missing_card = mc   # charts deferred callback inserts before this

        mh = tk.Frame(mc, bg=C['card']); mh.pack(fill='x', padx=16, pady=10)
        n_miss = len(without_data)
        tk.Label(mh, text=f'Tenants Missing Data — {month_lbl}',
                 font=FL, bg=C['card'], fg=C['text']).pack(side='left')
        tk.Label(mh, text=f'{n_miss} of {n_tenants} missing',
                 font=FN, bg=C['card'],
                 fg=C['red'] if n_miss else C['green']).pack(side='left', padx=(14,0))
        tk.Frame(mc, height=1, bg=C['border']).pack(fill='x')

        if not without_data:
            tk.Label(mc,
                     text=f'All {n_tenants} tenant{"s" if n_tenants != 1 else ""} '
                          f'have data for {month_lbl}.',
                     font=FN, bg=C['card'], fg=C['green'],
                     padx=16, pady=14).pack(anchor='w')
            return

        for r in without_data:
            tid  = r['id']
            row  = tk.Frame(mc, bg=C['card'], cursor='hand2')
            row.pack(fill='x')
            tk.Frame(row, height=1, bg=C['border']).pack(fill='x')
            body = tk.Frame(row, bg=C['card'], padx=16, pady=9)
            body.pack(fill='x')
            tk.Label(body, text=r['name'],
                     font=FN, bg=C['card'], fg=C['text']).pack(side='left')
            tk.Label(body, text='No data this month  →',
                     font=FS, bg=C['card'], fg=C['muted']).pack(side='right')

            def _click(e, t=tid): self.app.open_tenant(t)
            def _enter(e, b=body):
                b.config(bg=C['hover'])
                for ch in b.winfo_children(): ch.config(bg=C['hover'])
            def _leave(e, b=body):
                b.config(bg=C['card'])
                for ch in b.winfo_children(): ch.config(bg=C['card'])

            for w in [row, body] + list(body.winfo_children()):
                w.bind('<Button-1>', _click)
                w.bind('<Enter>',    _enter)
                w.bind('<Leave>',    _leave)

# ── Tenants (card grid) ───────────────────────────────────────────────

class TenantsPage(BasePage):
    def __init__(self, parent, app):
        super().__init__(parent, app)
        self._select_mode    = False
        self._selected       = set()
        self._select_vars    = {}
        self._render_gen     = 0
        self._search_after   = None

        hdr = tk.Frame(self, bg=C['bg']); hdr.pack(fill='x', padx=24, pady=(20,8))
        tk.Label(hdr, text='Tenants', font=FT, bg=C['bg']).pack(side='left')

        self._btn_add    = sbtn(hdr, '+ Add Tenant', self._add)
        self._btn_add.pack(side='right')
        self._btn_sel    = sbtn(hdr, 'Select', self._enter_select, style='muted')
        self._btn_sel.pack(side='right', padx=(0,6))
        self._btn_batch  = sbtn(hdr, 'Batch Export', self._batch_export, style='muted')
        self._btn_batch.pack(side='right', padx=(0,6))

        self._btn_del    = sbtn(hdr, 'Delete Selected (0)', self._delete_selected, style='danger')
        self._btn_cancel = sbtn(hdr, 'Cancel', self._exit_select, style='muted')

        srow = tk.Frame(self, bg=C['bg']); srow.pack(fill='x', padx=24, pady=(0,10))
        tk.Label(srow, text='Search:', font=FN, bg=C['bg']).pack(side='left')
        self.v_s = tk.StringVar(); self.v_s.trace_add('write', self._on_search_change)
        tk.Entry(srow, textvariable=self.v_s, font=FN, relief='solid', bd=1, width=30,
                 bg=C['input_bg'], fg=C['input_fg'],
                 insertbackground=C['input_fg']).pack(side='left', padx=6)
        self.sf = ScrollableFrame(self, bg=C['bg']); self.sf.pack(fill='both', expand=True, padx=16, pady=(0,12))

    def _on_search_change(self, *a):
        # Debounce — wait for a short pause in typing before rebuilding the
        # (possibly large) card grid, instead of doing it on every keystroke.
        if self._search_after is not None:
            try: self.after_cancel(self._search_after)
            except Exception: pass
        self._search_after = self.after(200, self.refresh)

    def refresh(self):
        self._search_after = None
        self._render_gen += 1
        gen = self._render_gen  # invalidates any in-flight chunked build below

        self.sf.activate_scroll()
        for w in self.sf.inner.winfo_children(): w.destroy()
        self._select_vars = {}
        q = self.v_s.get().lower()
        tenants = [t for t in db_tenants() if not q or q in t['name'].lower()]
        if not tenants:
            tk.Label(self.sf.inner, text='No tenants found. Click "+ Add Tenant" to get started.',
                     font=FN, bg=C['bg'], fg=C['muted']).pack(pady=40)
            return
        COLS = 4
        for col in range(COLS):
            self.sf.inner.columnconfigure(col, weight=1)

        # Render cards in small batches via `after` so a large tenant list
        # doesn't freeze the UI in one long blocking loop — the grid fills
        # in progressively instead. A stale batch (superseded by a newer
        # refresh(), e.g. from continued typing) checks `gen` and stops.
        CHUNK = 8
        def _build_chunk(start):
            if gen != self._render_gen:
                return
            end = min(start + CHUNK, len(tenants))
            for i in range(start, end):
                t = tenants[i]
                row, col = divmod(i, COLS)
                tid = t['id']
                if self._select_mode:
                    sv = tk.BooleanVar(value=tid in self._selected)
                    self._select_vars[tid] = sv
                    card = TenantCard(self.sf.inner, dict(t),
                                      lambda _tid=tid: self._toggle(_tid),
                                      select_var=sv)
                else:
                    card = TenantCard(self.sf.inner, dict(t), self._open)
                card.grid(row=row, column=col, padx=10, pady=10, sticky='nw')
            if end < len(tenants):
                self.after(1, lambda: _build_chunk(end))

        _build_chunk(0)

    def _enter_select(self):
        self._select_mode = True
        self._selected.clear()
        self._btn_add.pack_forget()
        self._btn_sel.pack_forget()
        self._btn_batch.pack_forget()
        self._btn_cancel.pack(side='right')
        self._btn_del.pack(side='right', padx=(0,6))
        self._upd_del_btn()
        self.refresh()

    def _exit_select(self):
        self._select_mode = False
        self._selected.clear()
        self._btn_del.pack_forget()
        self._btn_cancel.pack_forget()
        self._btn_add.pack(side='right')
        self._btn_sel.pack(side='right', padx=(0,6))
        self._btn_batch.pack(side='right', padx=(0,6))
        self.refresh()

    def _toggle(self, tid):
        if tid in self._selected:
            self._selected.discard(tid)
            if tid in self._select_vars: self._select_vars[tid].set(False)
        else:
            self._selected.add(tid)
            if tid in self._select_vars: self._select_vars[tid].set(True)
        self._upd_del_btn()

    def _upd_del_btn(self):
        n = len(self._selected)
        self._btn_del.config(text=f'Delete Selected ({n})')

    def _delete_selected(self):
        if not self._selected:
            messagebox.showinfo('No Selection', 'Select at least one tenant to delete.', parent=self)
            return
        n = len(self._selected)
        if not messagebox.askyesno('Confirm Delete',
                f'Delete {n} tenant{"s" if n > 1 else ""}?\n\n'
                f'All billing data for {"these tenants" if n > 1 else "this tenant"} will also be removed.',
                parent=self):
            return
        for tid in list(self._selected):
            db_del_tenant(tid)
        self._exit_select()
        self.app.refresh_all()

    def _add(self): TenantDialog(self, self.refresh)
    def _open(self, tid): self.app.open_tenant(tid)
    def _batch_export(self): BatchExportDialog(self, self.app)

# ── Tenant Detail Page ────────────────────────────────────────────────

class TenantDetailPage(BasePage):
    """
    Layout (3 cards):
    Card 1 -- Tenant header: [Back] [Logo] Name/Type/Rate/Status  [Edit|Save] [Delete]
    Card 2 -- Billing period + Payment options (inline edit with warning)
    Card 3 -- [Monthly|Yearly] < Period >  [Edit|Save] [PDF] [Excel]
              table rows + footer
    """

    def __init__(self, parent, app):
        super().__init__(parent, app)
        self._tid          = None
        self._tenant       = None
        self._view         = 'month'
        self._year         = datetime.now().year
        self._month        = datetime.now().month
        self._hdr_editing  = False
        self._tbl_editing  = False
        self._footer_frame = None
        self._last_bill    = None
        self._img_ref      = None
        self._img_ref_edit = None
        self._pay_entries  = []

        self._v_name    = tk.StringVar()
        self._v_type    = tk.StringVar()
        self._v_rate    = tk.StringVar()
        self._v_status  = tk.StringVar()
        self._v_vat     = tk.BooleanVar()
        self._v_vat_pct = tk.StringVar()
        self._v_wht     = tk.BooleanVar()
        self._v_wht_pct = tk.StringVar()
        self._edit_logo  = ''

        self._kg_items   = []
        self._tv_vat     = tk.BooleanVar()
        self._tv_vat_pct = tk.StringVar(value='12')
        self._tv_wht     = tk.BooleanVar()
        self._tv_wht_pct = tk.StringVar(value='2')

        # Manual overrides for the footer amounts — auto-filled from
        # calc_billing but the user can type over them; _ov_dirty tracks
        # which ones they've touched so kg/tax edits don't stomp overrides.
        self._tv_vatable = tk.StringVar()
        self._tv_vat_amt = tk.StringVar()
        self._tv_wht_amt = tk.StringVar()
        self._tv_total   = tk.StringVar()
        self._ov_dirty   = {'vatable': False, 'vat': False, 'wht': False, 'total': False}

        def _tax_ch(*a):
            if self._tbl_editing and self._footer_frame and self._footer_frame.winfo_exists():
                try: self._build_footer()
                except: pass
        self._tv_vat.trace_add('write', _tax_ch)
        self._tv_wht.trace_add('write', _tax_ch)

        self._period_sv = tk.StringVar()
        self._build()

    # ── Skeleton ──────────────────────────────────────────────────────

    def _build(self):
        # Back button — fixed at top, never scrolls
        nav = tk.Frame(self, bg=C['bg']); nav.pack(fill='x', padx=16, pady=(10,4))
        sbtn(nav, '← Back', self.app.show_tenants, style='muted').pack(anchor='w')

        # Single outer scroll — entire page content scrolls together
        self._main_scroll = ScrollableFrame(self, bg=C['bg'])
        self._main_scroll.pack(fill='both', expand=True)
        self._main_scroll.activate_scroll()
        si = self._main_scroll.inner

        # Card 1: header info
        self._hdr_card = tk.Frame(si, bg=C['card'],
                                   highlightbackground=C['border'], highlightthickness=1)
        self._hdr_card.pack(fill='x', padx=16, pady=(8,6))

        # Card 2: controls + table (flows naturally into outer scroll)
        self._tbl_card = tk.Frame(si, bg=C['card'],
                                   highlightbackground=C['border'], highlightthickness=1)
        self._tbl_card.pack(fill='x', padx=16, pady=(0,12))

        self._ctrl_holder = tk.Frame(self._tbl_card, bg=C['card'])
        self._ctrl_holder.pack(fill='x', padx=12, pady=(8,4))
        tk.Frame(self._tbl_card, bg=C['border'], height=1).pack(fill='x')

        self._tbl_inner = tk.Frame(self._tbl_card, bg=C['bg'])
        self._tbl_inner.pack(fill='x', pady=(0,4))

    # ── Entry point ───────────────────────────────────────────────────

    def load(self, tid):
        self._tid         = tid
        self._tenant      = dict(db_tenant(tid))
        self._hdr_editing = False
        self._tbl_editing = False
        self._period_sv.set(self._period_label())
        self._sync_hdr_vars()
        self._rebuild_header()
        self._rebuild_controls()
        self._load_table()
        # Re-claim the bind_all scroll handler (TenantListPage may have overwritten it)
        self._main_scroll.activate_scroll()

    def _sync_hdr_vars(self):
        t = self._tenant
        self._v_name.set(t['name'])
        self._v_type.set(t['type'] or '')
        self._v_rate.set(str(t['rate']))
        self._v_status.set(t['status'])
        self._v_vat.set(bool(t['vat_on']))
        self._v_vat_pct.set(str(t['vat_pct']))
        self._v_wht.set(bool(t['wht_on']))
        self._v_wht_pct.set(str(t['wht_pct']))
        self._edit_logo = t.get('logo_path', '')

    # =========== CARD 1: HEADER =======================================

    def _rebuild_header(self):
        for w in self._hdr_card.winfo_children(): w.destroy()
        if self._hdr_editing:
            self._build_hdr_edit()
        else:
            self._build_hdr_view()

    def _build_hdr_view(self):
        t   = self._tenant
        out = tk.Frame(self._hdr_card, bg=C['card'], padx=16, pady=14)
        out.pack(fill='both', expand=True)

        # Logo \u2014 large square on the left
        lf = tk.Frame(out, bg=C['logo_bg'], width=110, height=110)
        lf.pack(side='left', anchor='n', padx=(0,18)); lf.pack_propagate(False)
        self._draw_logo(lf, t.get('logo_path',''), t['name'], 110, '_img_ref')

        # Right section: name + fields + buttons
        rgt = tk.Frame(out, bg=C['card']); rgt.pack(side='left', fill='both', expand=True)

        # Buttons pinned to bottom-right \u2014 pack BEFORE content so they get bottom space
        btn_row = tk.Frame(rgt, bg=C['card'])
        btn_row.pack(side='bottom', anchor='e', pady=(6,0))
        sbtn(btn_row, 'Edit', self._start_hdr_edit, style='muted').pack(side='left', padx=(0,6))
        sbtn(btn_row, 'Delete', self._delete_tenant, style='danger').pack(side='left')

        # Name (large bold)
        tk.Label(rgt, text=t['name'], font=('Segoe UI',16,'bold'),
                 bg=C['card'], fg=C['text'], anchor='w').pack(anchor='w', pady=(0,6))

        def irow(label, value, value_fg=C['text']):
            r = tk.Frame(rgt, bg=C['card']); r.pack(anchor='w', pady=2)
            tk.Label(r, text=label, font=FL, bg=C['card'], fg=C['muted']).pack(side='left')
            tk.Label(r, text=value, font=FN, bg=C['card'], fg=value_fg).pack(side='left', padx=6)

        irow('PHP Per Unit:', f"\u20b1{t['rate']:,.4f}")
        irow('Type:', t['type'] or '\u2014')

        status_fg = C['green'] if t['status'] == 'active' else C['red']
        irow('Status:', t['status'].capitalize(), value_fg=status_fg)

        # Tax badges row \u2014 only shown when enabled
        if t['vat_on'] or t['wht_on']:
            badge_row = tk.Frame(rgt, bg=C['card']); badge_row.pack(anchor='w', pady=(4,0))
            if t['vat_on']:
                vat_lbl = f"VAT ENABLED ({t['vat_pct']:.0f}%)"
                tk.Label(badge_row, text=vat_lbl, font=('Segoe UI',8,'bold'),
                         bg=C['badge_vat_bg'], fg=C['badge_vat_fg'],
                         padx=6, pady=3, relief='flat').pack(side='left', padx=(0,6))
            if t['wht_on']:
                wht_lbl = f"WHT ENABLED ({t['wht_pct']:.0f}%)"
                tk.Label(badge_row, text=wht_lbl, font=('Segoe UI',8,'bold'),
                         bg=C['badge_wht_bg'], fg=C['badge_wht_fg'],
                         padx=6, pady=3, relief='flat').pack(side='left')

    def _build_hdr_edit(self):
        EB = C['edit_bg']
        out = tk.Frame(self._hdr_card, bg=EB, padx=16, pady=14)
        out.pack(fill='both', expand=True)

        # Logo column \u2014 large square + logo buttons below
        lc = tk.Frame(out, bg=EB); lc.pack(side='left', anchor='n', padx=(0,18))
        self._edit_logo_f = tk.Frame(lc, bg=C['logo_bg'], width=110, height=110)
        self._edit_logo_f.pack(); self._edit_logo_f.pack_propagate(False)
        self._refresh_edit_logo_preview()
        sbtn(lc, 'Change Logo', self._change_logo_edit, style='muted').pack(pady=(4,0), fill='x')
        sbtn(lc, 'Clear Logo',  self._clear_logo_edit,  style='muted').pack(pady=2,    fill='x')

        # Right section: fields + action buttons
        fc = tk.Frame(out, bg=EB); fc.pack(side='left', fill='both', expand=True)

        # Action buttons pinned to bottom-right \u2014 pack BEFORE fields
        btn_row = tk.Frame(fc, bg=EB); btn_row.pack(side='bottom', anchor='e', pady=(6,0))
        sbtn(btn_row, 'Save',   self._save_header,     style='success').pack(side='left', padx=(0,6))
        sbtn(btn_row, 'Cancel', self._cancel_hdr_edit, style='muted').pack(side='left', padx=(0,6))
        sbtn(btn_row, 'Delete', self._delete_tenant,   style='danger').pack(side='left')

        # Name entry
        tk.Label(fc, text='Tenant Name *', font=FL, bg=EB, fg=C['muted']).pack(anchor='w')
        tk.Entry(fc, textvariable=self._v_name, font=('Segoe UI',14,'bold'),
                 bg=C['input_bg'], fg=C['input_fg'], insertbackground=C['input_fg'],
                 width=28, relief='solid', bd=1).pack(anchor='w', pady=(0,6))

        def field(label, var, width=20, req=False):
            r = tk.Frame(fc, bg=EB); r.pack(anchor='w', fill='x', pady=2)
            mk = ' *' if req else ''
            tk.Label(r, text=label+mk, font=FL, bg=EB, fg=C['muted']).pack(side='left')
            tk.Entry(r, textvariable=var, font=FN, width=width, relief='solid', bd=1,
                     bg=C['input_bg'], fg=C['input_fg'],
                     insertbackground=C['input_fg']).pack(side='left', padx=6)

        field('PHP Per Unit:', self._v_rate, width=14, req=True)
        field('Type:', self._v_type, width=22)

        tax = tk.Frame(fc, bg=EB); tax.pack(anchor='w', pady=2)
        tk.Label(tax, text='VAT:', font=FL, bg=EB, fg=C['muted']).pack(side='left')
        tk.Checkbutton(tax, text='Enable', variable=self._v_vat, font=FN,
                       bg=EB, fg=C['text'], activebackground=EB,
                       selectcolor=C['input_bg']).pack(side='left')
        tk.Label(tax, text='%:', font=FN, bg=EB, fg=C['text']).pack(side='left', padx=(6,2))
        tk.Entry(tax, textvariable=self._v_vat_pct, width=5, font=FN, relief='solid', bd=1,
                 bg=C['input_bg'], fg=C['input_fg'],
                 insertbackground=C['input_fg']).pack(side='left', padx=(0,14))
        tk.Label(tax, text='WHT:', font=FL, bg=EB, fg=C['muted']).pack(side='left')
        tk.Checkbutton(tax, text='Enable', variable=self._v_wht, font=FN,
                       bg=EB, fg=C['text'], activebackground=EB,
                       selectcolor=C['input_bg']).pack(side='left')
        tk.Label(tax, text='%:', font=FN, bg=EB, fg=C['text']).pack(side='left', padx=(6,2))
        tk.Entry(tax, textvariable=self._v_wht_pct, width=5, font=FN, relief='solid', bd=1,
                 bg=C['input_bg'], fg=C['input_fg'],
                 insertbackground=C['input_fg']).pack(side='left')

        sr = tk.Frame(fc, bg=EB); sr.pack(anchor='w', pady=2)
        tk.Label(sr, text='Status:', font=FL, bg=EB, fg=C['muted']).pack(side='left')
        for val, lbl in [('active','Active'),('inactive','Inactive')]:
            tk.Radiobutton(sr, text=lbl, variable=self._v_status, value=val,
                           font=FN, bg=EB, fg=C['text'], activebackground=EB,
                           selectcolor=C['input_bg']).pack(side='left', padx=4)

    def _draw_logo(self, frame, path, name, size=72, ref_attr='_img_ref'):
        for w in frame.winfo_children(): w.destroy()
        loaded = False
        if path and os.path.exists(path):
            try:
                if PIL_OK:
                    img = Image.open(path).resize((size,size), Image.LANCZOS)
                    ref = ImageTk.PhotoImage(img)
                else:
                    ref = tk.PhotoImage(file=path)
                setattr(self, ref_attr, ref)
                tk.Label(frame, image=ref, bg=C['logo_bg']).pack(expand=True)
                loaded = True
            except: pass
        if not loaded:
            init = name[0].upper() if name else '?'
            tk.Label(frame, text=init, font=('Segoe UI',22,'bold'),
                     bg=C['accent'], fg='white').pack(fill='both', expand=True)

    def _refresh_edit_logo_preview(self):
        nm = self._v_name.get() or (self._tenant['name'] if self._tenant else '?')
        self._draw_logo(self._edit_logo_f, self._edit_logo, nm, 110, '_img_ref_edit')

    def _change_logo_edit(self):
        p = filedialog.askopenfilename(title='Select Logo',
            filetypes=[('Images','*.png *.jpg *.jpeg *.gif *.bmp'),('All','*.*')])
        if p: self._edit_logo = p; self._refresh_edit_logo_preview()

    def _clear_logo_edit(self):
        self._edit_logo = ''; self._refresh_edit_logo_preview()

    def _start_hdr_edit(self):
        self._hdr_editing = True; self._sync_hdr_vars(); self._rebuild_header()

    def _cancel_hdr_edit(self):
        self._hdr_editing = False; self._sync_hdr_vars(); self._rebuild_header()

    def _save_header(self):
        name   = self._v_name.get().strip()
        rate_s = self._v_rate.get().strip()
        if not name:
            messagebox.showwarning('Required', 'Tenant Name is required.'); return
        if not rate_s:
            messagebox.showwarning('Required', 'PHP per Unit is required.'); return
        try:
            rate    = float(rate_s)
            vat_pct = float(self._v_vat_pct.get() or 12)
            wht_pct = float(self._v_wht_pct.get() or 2)
        except ValueError:
            messagebox.showwarning('Invalid', 'Rate, VAT %, and WHT % must be numbers.'); return
        dup = _q("SELECT id FROM tenants WHERE name=? AND id!=?", (name, self._tid), one=True)
        if dup:
            if not messagebox.askyesno('Duplicate Name',
                    f'A tenant named "{name}" already exists.\nProceed anyway?'):
                return
        try:
            db_save_tenant(self._tid, name, self._v_type.get().strip(), self._edit_logo,
                           rate, self._v_vat.get(), vat_pct, self._v_wht.get(), wht_pct,
                           self._v_status.get(), self._tenant.get('notes',''))
        except Exception as ex:
            messagebox.showerror('Error', f'Could not save: {ex}'); return
        self._tenant      = dict(db_tenant(self._tid))
        self._hdr_editing = False
        self._rebuild_header(); self._rebuild_controls(); self._load_table()
        self.app.refresh_tenants()

    def _delete_tenant(self):
        if messagebox.askyesno('Delete',
                f'Delete tenant "{self._tenant["name"]}"?\nAll data will be removed.'):
            db_del_tenant(self._tid)
            self.app.show_tenants(); self.app.refresh_tenants()

    # =========== CARD 2 CONTROLS ======================================

    def _rebuild_controls(self):
        for w in self._ctrl_holder.winfo_children(): w.destroy()

        # Row 1: view toggles (left) + action buttons (right)
        row1 = tk.Frame(self._ctrl_holder, bg=C['card'])
        row1.pack(fill='x', pady=(0,6))

        vt = tk.Frame(row1, bg=C['card']); vt.pack(side='left')
        for val, lbl in [('month','Monthly View'),('year','Yearly View')]:
            active = (val == self._view)
            bg_ = C['accent'] if active else C['muted_btn']
            fg_ = 'white' if active else C['muted_btn_fg']
            tk.Button(vt, text=lbl, font=FN, bg=bg_, fg=fg_, relief='flat',
                      cursor='hand2', padx=10, pady=5,
                      command=lambda v=val: self._set_view(v)).pack(side='left', padx=(0,3))

        rgt = tk.Frame(row1, bg=C['card']); rgt.pack(side='right')
        if self._tbl_editing:
            sbtn(rgt, 'Save',   self._save_table,      style='success').pack(side='left', padx=(0,4))
            sbtn(rgt, 'Cancel', self._cancel_tbl_edit, style='muted').pack(side='left', padx=(0,4))
        else:
            sbtn(rgt, 'Edit',   self._start_tbl_edit,  style='muted').pack(side='left', padx=(0,4))
        sbtn(rgt, 'Generate PDF',   self._gen_pdf,      style='success').pack(side='left', padx=(0,4))
        sbtn(rgt, 'Generate Excel', self._export_excel, style='muted').pack(side='left')

        # Row 2: period navigation (left only)
        row2 = tk.Frame(self._ctrl_holder, bg=C['card'])
        row2.pack(fill='x')

        sbtn(row2, '<', self._prev_period, style='muted').pack(side='left')
        tk.Label(row2, textvariable=self._period_sv, font=FL, bg=C['card'], width=16,
                 anchor='center').pack(side='left', padx=6)
        sbtn(row2, '>', self._next_period, style='muted').pack(side='left')

    def _period_label(self):
        if self._view == 'month':
            return datetime(self._year, self._month, 1).strftime('%B %Y')
        return str(self._year)

    def _set_view(self, view):
        self._view = view; self._tbl_editing = False
        self._period_sv.set(self._period_label())
        self._rebuild_controls(); self._load_table()

    def _prev_period(self):
        if self._view == 'month':
            if self._month == 1: self._month, self._year = 12, self._year-1
            else: self._month -= 1
        else:
            self._year -= 1
        self._tbl_editing = False
        self._period_sv.set(self._period_label())
        self._rebuild_controls(); self._load_table()

    def _next_period(self):
        if self._view == 'month':
            if self._month == 12: self._month, self._year = 1, self._year+1
            else: self._month += 1
        else:
            self._year += 1
        self._tbl_editing = False
        self._period_sv.set(self._period_label())
        self._rebuild_controls(); self._load_table()

    # =========== TABLE ================================================

    def _load_table(self):
        for w in self._tbl_inner.winfo_children(): w.destroy()
        self._kg_items.clear()
        self._footer_frame = None
        if self._view == 'month':
            self._build_month_table()
        else:
            self._build_year_table()

    def _build_month_table(self):
        t    = self._tenant
        rate = t['rate']
        data = db_month_data(self._tid, self._year, self._month)
        abbr = datetime(self._year, self._month, 1).strftime('%b').upper()
        BRD  = C['border']
        HDR  = '#4472C4'

        # 60%-wide centered host — table + footer live here together
        tbl_host = tk.Frame(self._tbl_inner, bg=C['bg'])
        tbl_host.pack(fill='x', pady=(8,4))

        # Grid table — all cells share the exact same column positions
        tbl = tk.Frame(tbl_host, bg=BRD)
        tbl.pack(fill='x')

        # col: 0=Date 1=sep 2=Kilos 3=sep 4=PHP/Unit 5=sep 6=Total
        tbl.columnconfigure(0, minsize=130)
        tbl.columnconfigure(1, minsize=1)
        tbl.columnconfigure(2, minsize=90)
        tbl.columnconfigure(3, minsize=1)
        tbl.columnconfigure(4, minsize=115)
        tbl.columnconfigure(5, minsize=1)
        tbl.columnconfigure(6, weight=1, minsize=115)

        for gc, txt in zip([0,2,4,6], ['Date','Kilos','PHP Per Unit','Total PHP']):
            tk.Label(tbl, text=txt, font=FL, bg=HDR, fg='white',
                     anchor='w', pady=6, padx=8).grid(row=0, column=gc, sticky='nsew')
        for sc in [1,3,5]:
            tk.Frame(tbl, bg=C['border']).grid(row=0, column=sc, sticky='nsew')

        for ridx, d in enumerate(data):
            gr = ridx + 1  # grid row (0 is header)
            day_n  = int(d['dt'][-2:])
            date_s = f"{day_n:02d}-{abbr}"
            has_kg = bool(d['kg'])
            row_bg = (C['row_kg_a'] if ridx%2==0 else C['row_kg_b']) if has_kg else \
                     (C['row_a'] if ridx%2==0 else C['row_b'])

            kg_var    = tk.StringVar(value=f"{d['kg']:.0f}" if has_kg else '')
            total_var = tk.StringVar()

            def _upd(kv=kg_var, tv=total_var, r=rate):
                try: kg = float(kv.get() or 0)
                except: kg = 0.0
                tv.set(f"\u20b1{kg*r:,.2f}")
                self._update_footer()

            kg_var.trace_add('write', lambda *a, f=_upd: f())
            _upd()

            tk.Label(tbl, text=date_s, font=FN, bg=row_bg, anchor='w',
                     padx=8, pady=4).grid(row=gr, column=0, sticky='nsew')
            tk.Frame(tbl, bg=BRD).grid(row=gr, column=1, sticky='nsew')

            kg_e = tk.Entry(tbl, textvariable=kg_var, font=FN, justify='left',
                            relief='flat', highlightthickness=0,
                            readonlybackground=row_bg, bg=row_bg, state='readonly')
            kg_e.grid(row=gr, column=2, sticky='nsew', padx=4, pady=2)
            tk.Frame(tbl, bg=BRD).grid(row=gr, column=3, sticky='nsew')

            tk.Label(tbl, text=f"\u20b1{rate:,.2f}", font=FN, bg=row_bg,
                     anchor='w', padx=8, pady=4).grid(row=gr, column=4, sticky='nsew')
            tk.Frame(tbl, bg=BRD).grid(row=gr, column=5, sticky='nsew')

            tk.Label(tbl, textvariable=total_var, font=FN, bg=row_bg,
                     anchor='w', padx=8, pady=4).grid(row=gr, column=6, sticky='nsew')

            self._kg_items.append({'dt': d['dt'], 'id': d['id'], 'var': kg_var,
                                    'entry': kg_e, 'bg': row_bg})

        if self._tbl_editing:
            for item in self._kg_items:
                item['entry'].config(state='normal', relief='solid',
                                     bg=C['input_bg'], fg=C['input_fg'],
                                     insertbackground=C['input_fg'])

        # Build footer: when editing we use the editable footer frame;
        # when not editing, insert aligned summary rows into the same grid
        # so the columns line up with the table cells.
        total_kg = sum((float(it['var'].get() or 0) for it in self._kg_items), 0.0)
        gross = rate * total_kg
        vatable = gross
        vat_amt = vatable * t['vat_pct'] / 100 if t['vat_on'] else 0.0
        wht_amt = vatable * t['wht_pct'] / 100 if t['wht_on'] else 0.0
        total_due = vatable + vat_amt - wht_amt

        if self._tbl_editing:
            self._footer_frame = tk.Frame(tbl_host, bg=C['card'])
            self._footer_frame.pack(fill='x', pady=(2,0))
            self._build_footer()
        else:
            # helper to add a single cell in the grid preserving column widths
            def _add_cell(r, c, txt, bg=None, bold=False, anchor='w'):
                fnt = ('Segoe UI',10,'bold') if bold else FN
                lb = tk.Label(tbl, text=txt, font=fnt, bg=(bg or C['row_b']),
                              anchor=anchor, padx=8, pady=4)
                lb.grid(row=r, column=c, sticky='nsew')

            srow = len(data) + 1
            # VATABLE SALES row with KG, Rate, Amount aligned to columns 2,4,6
            _add_cell(srow, 0, 'VATABLE SALES', bg=C['footer_row'], bold=False, anchor='w')
            _add_cell(srow, 2, f"{total_kg:.0f}" if total_kg else '', bg=C['footer_row'])
            _add_cell(srow, 4, f"₱{rate:,.2f}", bg=C['footer_row'])
            _add_cell(srow, 6, f"₱{vatable:,.2f}", bg=C['footer_row'])
            srow += 1
            if t['vat_on']:
                _add_cell(srow, 0, 'ADD: VAT', bg=C['footer_row'], anchor='w')
                _add_cell(srow, 2, '', bg=C['footer_row'])
                _add_cell(srow, 4, '', bg=C['footer_row'])
                _add_cell(srow, 6, f"₱{vat_amt:,.2f}", bg=C['footer_row'])
                srow += 1
            if t['wht_on']:
                _add_cell(srow, 0, f"LESS: WITHHOLDING TAX ({t['wht_pct']:.0f}%)", bg=C['footer_row'], anchor='w')
                _add_cell(srow, 2, '', bg=C['footer_row'])
                _add_cell(srow, 4, '', bg=C['footer_row'])
                _add_cell(srow, 6, f"₱{wht_amt:,.2f}", bg=C['footer_row'])
                srow += 1
            _add_cell(srow, 0, 'TOTAL AMOUNT DUE', bg=C['footer_total'], bold=True, anchor='w')
            _add_cell(srow, 2, '', bg=C['footer_total'])
            _add_cell(srow, 4, '', bg=C['footer_total'])
            _add_cell(srow, 6, f"₱{total_due:,.2f}", bg=C['footer_total'], bold=True)

        def _resize_month(e):
            pad = max(0, int(e.width * 0.20))
            tbl.pack_configure(fill='x', padx=pad)
            if self._footer_frame and self._footer_frame.winfo_exists():
                self._footer_frame.pack_configure(fill='x', padx=pad)

        tbl_host.bind('<Configure>', _resize_month)

    def _build_year_table(self):
        t    = self._tenant
        rate = t['rate']
        data = db_year_data(self._tid, self._year)
        BRD  = C['border']
        HDR  = '#4472C4'

        # 60%-wide centered host — table + footer live here together
        ytbl_host = tk.Frame(self._tbl_inner, bg=C['bg'])
        ytbl_host.pack(fill='x', pady=(8,4))

        # Grid table for year view
        ytbl = tk.Frame(ytbl_host, bg=BRD)
        ytbl.pack(fill='x')

        # cols: 0=Month 1=sep 2=KG 3=sep 4=Rate 5=sep 6=Gross 7=sep 8=VAT 9=sep 10=WHT 11=sep 12=Total
        ytbl.columnconfigure(0, minsize=120)
        ytbl.columnconfigure(2, minsize=80)
        ytbl.columnconfigure(4, minsize=100)
        ytbl.columnconfigure(6, minsize=110)
        ytbl.columnconfigure(8, minsize=90)
        ytbl.columnconfigure(10, minsize=90)
        ytbl.columnconfigure(12, weight=1, minsize=110)
        for sc in [1,3,5,7,9,11]: ytbl.columnconfigure(sc, minsize=1)

        YHDRS  = ['Month','KG','Rate/KG','Gross','VAT','WHT','Total Due']
        YGCOLS = [0,2,4,6,8,10,12]

        for gc, txt in zip(YGCOLS, YHDRS):
            tk.Label(ytbl, text=txt, font=FL, bg=HDR, fg='white',
                     anchor='w', pady=6, padx=8).grid(row=0, column=gc, sticky='nsew')
        for sc in [1,3,5,7,9,11]:
            tk.Frame(ytbl, bg=C['border']).grid(row=0, column=sc, sticky='nsew')

        for ridx, d in enumerate(data):
            gr = ridx + 1
            mn  = datetime(self._year, d['month'], 1).strftime('%B')
            kg  = d['kg']
            g, vt, va, wh, td = calc_billing(rate, kg, t['vat_on'], t['vat_pct'], t['wht_on'], t['wht_pct'])
            row_bg = (C['row_kg_a'] if ridx%2==0 else C['row_kg_b']) if kg else \
                     (C['row_a'] if ridx%2==0 else C['row_b'])
            vals = [mn, f"{kg:,.2f}", f"\u20b1{rate:,.2f}", f"\u20b1{g:,.2f}",
                    f"\u20b1{va:,.2f}", f"\u20b1{wh:,.2f}", f"\u20b1{td:,.2f}"]
            for gc, v in zip(YGCOLS, vals):
                tk.Label(ytbl, text=v, font=FN, bg=row_bg, anchor='w',
                         padx=8, pady=4).grid(row=gr, column=gc, sticky='nsew')
            for sc in [1,3,5,7,9,11]:
                tk.Frame(ytbl, bg=BRD).grid(row=gr, column=sc, sticky='nsew')

        total_kg = sum(d['kg'] for d in data)
        g, vt, va, wh, td = calc_billing(rate, total_kg, t['vat_on'], t['vat_pct'], t['wht_on'], t['wht_pct'])
        foot = tk.Frame(ytbl_host, bg=C['card']); foot.pack(fill='x', pady=(2,0))
        self._footer_frame = foot

        def _resize_year(e):
            pad = max(0, int(e.width * 0.20))
            ytbl.pack_configure(fill='x', padx=pad)
            foot.pack_configure(fill='x', padx=pad)

        ytbl_host.bind('<Configure>', _resize_year)
        for item in [
            ('VATABLE SALES', f"{total_kg:,.2f}", False, C['footer_row']),
            ('ADD: VAT',     f"\u20b1{va:,.2f}", False, C['footer_row']) if t['vat_on'] else None,
            (f"LESS: WITHHOLDING TAX ({t['wht_pct']:.0f}%)", f"\u20b1{wh:,.2f}", False, C['footer_row']) if t['wht_on'] else None,
            ('TOTAL AMOUNT DUE', f"\u20b1{td:,.2f}", True, C['footer_total']),
        ]:
            if item is None: continue
            lbl, val, bold, bg = item
            fr = tk.Frame(foot, bg=BRD); fr.pack(fill='x', pady=(0,1))
            inn = tk.Frame(fr, bg=bg); inn.pack(fill='x')
            fnt = ('Segoe UI',10,'bold') if bold else FN
            tk.Label(inn, text=lbl, font=fnt, bg=bg, fg=C['text'],
                     anchor='w', padx=10, pady=4).pack(side='left')
            tk.Label(inn, text=val, font=fnt, bg=bg, fg=C['text'],
                     anchor='w', padx=12, pady=4).pack(side='left')

    # =========== FOOTER ===============================================

    def _build_footer(self):
        if not self._footer_frame or not self._footer_frame.winfo_exists():
            return
        for w in self._footer_frame.winfo_children(): w.destroy()

        t = self._tenant
        vat_on  = self._tv_vat.get() if self._tbl_editing else bool(t['vat_on'])
        wht_on  = self._tv_wht.get() if self._tbl_editing else bool(t['wht_on'])
        try: vat_pct = float(self._tv_vat_pct.get()) if self._tbl_editing else float(t['vat_pct'])
        except: vat_pct = float(t['vat_pct'])
        try: wht_pct = float(self._tv_wht_pct.get()) if self._tbl_editing else float(t['wht_pct'])
        except: wht_pct = float(t['wht_pct'])

        total_kg = sum((float(it['var'].get() or 0) for it in self._kg_items), 0.0)
        rate = t['rate']
        gross, vatable, vat_amt, wht_amt, total_due = calc_billing(
            rate, total_kg, vat_on, vat_pct, wht_on, wht_pct)

        def _eff(var, fallback):
            try: return float(var.get().replace(',', ''))
            except: return fallback

        if self._tbl_editing:
            # Keep override fields synced to the computed value unless the
            # user has manually typed into that specific field.
            if not self._ov_dirty['vatable']: self._tv_vatable.set(f"{vatable:.2f}")
            if not self._ov_dirty['vat']:     self._tv_vat_amt.set(f"{vat_amt:.2f}")
            if not self._ov_dirty['wht']:     self._tv_wht_amt.set(f"{wht_amt:.2f}")
            if not self._ov_dirty['total']:   self._tv_total.set(f"{total_due:.2f}")
            vatable_eff   = _eff(self._tv_vatable, vatable)
            vat_amt_eff   = _eff(self._tv_vat_amt, vat_amt)
            wht_amt_eff   = _eff(self._tv_wht_amt, wht_amt)
            total_due_eff = _eff(self._tv_total, total_due)
        else:
            vatable_eff, vat_amt_eff, wht_amt_eff, total_due_eff = vatable, vat_amt, wht_amt, total_due

        BRD = C['border']

        def frow(lbl, val, bg=None, bold=False):
            bg = bg or C['footer_row']
            fr = tk.Frame(self._footer_frame, bg=BRD); fr.pack(fill='x', pady=(0,1))
            inn = tk.Frame(fr, bg=bg); inn.pack(fill='x')
            fnt = ('Segoe UI',10,'bold') if bold else FN
            tk.Label(inn, text=lbl, font=fnt, bg=bg, fg=C['text'],
                     anchor='w', padx=10, pady=4).pack(side='left')
            tk.Label(inn, text=val, font=fnt, bg=bg, fg=C['text'],
                     anchor='w', padx=12, pady=4).pack(side='left')

        def frow_summary(lbl, kg_val, rate_val, amt_val, bg=None, bold=False):
            bg = bg or C['footer_row']
            fr = tk.Frame(self._footer_frame, bg=BRD); fr.pack(fill='x', pady=(0,1))
            inn = tk.Frame(fr, bg=bg); inn.pack(fill='x')
            fnt = ('Segoe UI',10,'bold') if bold else FN
            tk.Label(inn, text=lbl, font=fnt, bg=bg, fg=C['text'],
                     anchor='w', padx=10, pady=4).pack(side='left')
            if kg_val != '':
                tk.Label(inn, text=kg_val, font=fnt, bg=bg, fg=C['text'],
                         anchor='w', padx=(20,10), pady=4).pack(side='left')
            if rate_val != '':
                tk.Label(inn, text=rate_val, font=fnt, bg=bg, fg=C['text'],
                         anchor='w', padx=10, pady=4).pack(side='left')
            tk.Label(inn, text=amt_val, font=fnt, bg=bg, fg=C['text'],
                     anchor='w', padx=10, pady=4).pack(side='left')

        def frow_edit(lbl, var, dirty_key, bg=None, bold=False):
            bg = bg or C['footer_row']
            fr = tk.Frame(self._footer_frame, bg=BRD); fr.pack(fill='x', pady=(0,1))
            inn = tk.Frame(fr, bg=bg); inn.pack(fill='x')
            fnt = ('Segoe UI',10,'bold') if bold else FN
            tk.Label(inn, text=lbl, font=fnt, bg=bg, fg=C['text'],
                     anchor='w', padx=10, pady=4).pack(side='left')
            e = tk.Entry(inn, textvariable=var, font=fnt, justify='right',
                         relief='solid', bd=1, width=14, bg=C['input_bg'],
                         fg=C['input_fg'], insertbackground=C['input_fg'])
            e.pack(side='right', padx=10, pady=2)
            e.bind('<KeyRelease>', lambda ev, k=dirty_key: self._ov_dirty.__setitem__(k, True))

        if self._tbl_editing:
            frow_edit('VATABLE SALES', self._tv_vatable, 'vatable')
            if vat_on:
                frow_edit('ADD: VAT', self._tv_vat_amt, 'vat')
            if wht_on:
                frow_edit(f'LESS: WITHHOLDING TAX ({wht_pct:.0f}%)', self._tv_wht_amt, 'wht')
            frow_edit('TOTAL AMOUNT DUE', self._tv_total, 'total', bg=C['footer_total'], bold=True)
        else:
            frow_summary('VATABLE SALES', f"{total_kg:.0f}", f"₱{rate:.2f}", f"₱{vatable:,.2f}")
            if vat_on:
                frow_summary('ADD: VAT', '', '', f"₱{vat_amt:,.2f}")
            if wht_on:
                frow_summary(f'LESS: WITHHOLDING TAX ({wht_pct:.0f}%)', '', '', f"₱{wht_amt:,.2f}")
            frow_summary('TOTAL AMOUNT DUE', '', '', f"₱{total_due:,.2f}", bg=C['footer_total'], bold=True)

        if self._tbl_editing:
            EB = C['edit_bg']
            bar = tk.Frame(self._footer_frame, bg=EB, padx=10, pady=6)
            bar.pack(fill='x', pady=(4,0))
            tk.Label(bar, text='Tax settings:', font=FL, bg=EB, fg=C['text']).pack(side='left')
            tk.Checkbutton(bar, text='VAT', variable=self._tv_vat, font=FN,
                           bg=EB, fg=C['text'], activebackground=EB,
                           selectcolor=C['input_bg']).pack(side='left', padx=(10,2))
            tk.Label(bar, text='%', font=FN, bg=EB, fg=C['text']).pack(side='left')
            tk.Entry(bar, textvariable=self._tv_vat_pct, width=5, font=FN, relief='solid', bd=1,
                     bg=C['input_bg'], fg=C['input_fg'],
                     insertbackground=C['input_fg']).pack(side='left', padx=(2,12))
            tk.Checkbutton(bar, text='WHT', variable=self._tv_wht, font=FN,
                           bg=EB, fg=C['text'], activebackground=EB,
                           selectcolor=C['input_bg']).pack(side='left', padx=(0,2))
            tk.Label(bar, text='%', font=FN, bg=EB, fg=C['text']).pack(side='left')
            tk.Entry(bar, textvariable=self._tv_wht_pct, width=5, font=FN, relief='solid', bd=1,
                     bg=C['input_bg'], fg=C['input_fg'],
                     insertbackground=C['input_fg']).pack(side='left', padx=2)

        if total_kg > 0 and self._view == 'month':
            lbl_t = datetime(self._year, self._month, 1).strftime('%B %Y')
            ps    = f'{self._year}-{self._month:02d}-01'
            days_ = calendar.monthrange(self._year, self._month)[1]
            pe    = f'{self._year}-{self._month:02d}-{days_:02d}'
            self._last_bill = (self._tid, lbl_t, ps, pe, total_kg,
                               rate, gross, vatable_eff, vat_amt_eff, wht_amt_eff, total_due_eff)
        else:
            self._last_bill = None

    def _update_footer(self):
        if self._footer_frame and self._footer_frame.winfo_exists():
            try: self._build_footer()
            except: pass

    # =========== TABLE EDIT ===========================================

    def _start_tbl_edit(self):
        if self._view != 'month':
            messagebox.showinfo('Monthly Only', 'Table editing is only available in Monthly View.'); return
        if not messagebox.askyesno('Edit Table',
                'You are about to edit kilogram data for this period.\n\n'
                'All Kilos cells will become editable.\nContinue?'):
            return
        self._tbl_editing = True
        t = self._tenant
        self._tv_vat.set(bool(t['vat_on'])); self._tv_vat_pct.set(str(t['vat_pct']))
        self._tv_wht.set(bool(t['wht_on'])); self._tv_wht_pct.set(str(t['wht_pct']))
        self._ov_dirty = {'vatable': False, 'vat': False, 'wht': False, 'total': False}
        for item in self._kg_items:
            item['entry'].config(state='normal', relief='solid',
                                 bg=C['input_bg'], fg=C['input_fg'],
                                 insertbackground=C['input_fg'])
        self._rebuild_controls(); self._build_footer()

    def _cancel_tbl_edit(self):
        self._tbl_editing = False
        self._rebuild_controls(); self._load_table()

    def _save_table(self):
        for item in self._kg_items:
            try:
                kg = float(item['var'].get() or 0)
                if kg < 0: kg = 0.0
            except ValueError:
                kg = 0.0
            if kg > 0:       db_upsert(self._tid, item['dt'], kg)
            elif item['id']: db_del_con(item['id'])
        try:
            vat_pct = float(self._tv_vat_pct.get() or 12)
            wht_pct = float(self._tv_wht_pct.get() or 2)
        except: vat_pct, wht_pct = 12.0, 2.0
        t = self._tenant
        db_save_tenant(t['id'], t['name'], t['type'], t.get('logo_path',''),
                       t['rate'], self._tv_vat.get(), vat_pct,
                       self._tv_wht.get(), wht_pct, t['status'], t.get('notes',''))
        self._tenant      = dict(db_tenant(self._tid))
        self._tbl_editing = False
        self._rebuild_header(); self._rebuild_controls(); self._load_table()
        messagebox.showinfo('Saved', 'Data saved successfully.')

    # =========== ACTIONS ==============================================

    def _gen_pdf(self):
        if not PDF_OK:
            messagebox.showerror('Missing', 'Run: pip install reportlab'); return
        if self._view != 'month':
            messagebox.showinfo('Monthly Only', 'PDF is available for Monthly View only.'); return
        data = db_month_data(self._tid, self._year, self._month)
        if not sum(d['kg'] for d in data):
            messagebox.showinfo('No Data', 'No kg data for this period.'); return
        import tempfile
        t = self._tenant
        tmp = tempfile.NamedTemporaryFile(
            suffix='.pdf', delete=False,
            prefix=f"billing_{t['name'].replace(' ','_')}_{self._year}_{self._month:02d}_")
        tmp_path = tmp.name; tmp.close()
        ok, msg = generate_pdf(t, self._year, self._month, data, tmp_path)
        if ok:
            if self._last_bill: db_save_bill(*self._last_bill); self.app.refresh_dash()
            try:
                os.startfile(tmp_path)
            except Exception:
                messagebox.showinfo('PDF Ready', f'PDF saved to:\n{tmp_path}')
        else:
            messagebox.showerror('Error', msg)

    def _export_excel(self):
        t = self._tenant
        if self._view == 'month':
            data    = db_month_data(self._tid, self._year, self._month)
            default = f"report_{t['name'].replace(' ','_')}_{self._year}_{self._month:02d}.xlsx"
            path    = filedialog.asksaveasfilename(defaultextension='.xlsx',
                      filetypes=[('Excel','*.xlsx')], initialfile=default)
            if not path: return
            ok, msg = export_month_excel(t, self._year, self._month, data, path)
        else:
            data    = db_year_data(self._tid, self._year)
            default = f"year_{t['name'].replace(' ','_')}_{self._year}.xlsx"
            path    = filedialog.asksaveasfilename(defaultextension='.xlsx',
                      filetypes=[('Excel','*.xlsx')], initialfile=default)
            if not path: return
            ok, msg = export_year_excel(t, self._year, data, path)
        if ok:
            if messagebox.askyesno('Done', 'Excel saved. Open?'):
                try: os.startfile(path)
                except: pass
        else:
            messagebox.showerror('Error', msg)

    def refresh(self):
        if self._tid: self.load(self._tid)


# ── Import ─────────────────────────────────────────────────────────────

class ImportPage(BasePage):
    _MONTHS = ['January','February','March','April','May','June',
               'July','August','September','October','November','December']

    # Tenant Data template/import column headers, in the order the template writes them.
    _TENANT_HEADERS = ['Tenant Name', 'Type', 'Rate (PHP/KG)', 'VAT Enabled (Yes/No)',
                        'VAT %', 'WHT Enabled (Yes/No)', 'WHT %',
                        'Status (active/inactive)', 'Notes']
    _TENANT_REQUIRED = ['Tenant Name', 'Rate (PHP/KG)']

    def __init__(self, parent, app):
        super().__init__(parent, app)
        self._build()

    def _build(self):
        now = datetime.now()

        # ── Page title ──────────────────────────────────────────────────
        hdr = tk.Frame(self, bg=C['bg']); hdr.pack(fill='x', padx=24, pady=(20,10))
        tk.Label(hdr, text='Import from Excel', font=FT, bg=C['bg']).pack(side='left')

        # ── Settings card ───────────────────────────────────────────────
        card = tk.Frame(self, bg=C['card'],
                        highlightbackground=C['border'], highlightthickness=1)
        card.pack(fill='x', padx=24, pady=(0,12))
        body = tk.Frame(card, bg=C['card'], padx=20, pady=16)
        body.pack(fill='x')

        LW = 12  # label column width

        # Import type row — must be chosen before file/template actions
        tr = tk.Frame(body, bg=C['card']); tr.pack(fill='x', pady=(0,8))
        tk.Label(tr, text='Import Type:', font=FL, bg=C['card'],
                 width=LW, anchor='w').pack(side='left')
        self.v_itype = tk.StringVar(value='Billing Data')
        ttk.Combobox(tr, textvariable=self.v_itype,
                     values=['Billing Data', 'Tenant Data'],
                     state='readonly', width=16, font=FN).pack(side='left')

        # File row
        fr = tk.Frame(body, bg=C['card']); fr.pack(fill='x', pady=(0,8))
        tk.Label(fr, text='Excel File:', font=FL, bg=C['card'],
                 width=LW, anchor='w').pack(side='left')
        self.v_file = tk.StringVar()
        tk.Entry(fr, textvariable=self.v_file, font=FN, width=52,
                 relief='solid', bd=1, state='readonly',
                 bg=C['input_bg'], fg=C['input_fg'],
                 readonlybackground=C['input_bg']).pack(side='left', padx=(0,8))
        sbtn(fr, 'Browse…', self._browse).pack(side='left')

        # Sheet name row
        sr = tk.Frame(body, bg=C['card']); sr.pack(fill='x', pady=(0,8))
        tk.Label(sr, text='Sheet Name:', font=FL, bg=C['card'],
                 width=LW, anchor='w').pack(side='left')
        self.v_sheet = tk.StringVar(value='Sheet2')
        tk.Entry(sr, textvariable=self.v_sheet, font=FN, width=22,
                 relief='solid', bd=1,
                 bg=C['input_bg'], fg=C['input_fg'],
                 insertbackground=C['input_fg']).pack(side='left')

        # Period row (month + year) — only applicable to Billing Data imports
        self._period_row = tk.Frame(body, bg=C['card'])
        self._period_row.pack(fill='x', pady=(0,14))
        tk.Label(self._period_row, text='Period:', font=FL, bg=C['card'],
                 width=LW, anchor='w').pack(side='left')
        self.v_month = tk.StringVar(value=self._MONTHS[now.month - 1])
        self.v_year  = tk.StringVar(value=str(now.year))
        month_cb = ttk.Combobox(self._period_row, textvariable=self.v_month,
                                 values=self._MONTHS, state='readonly', width=14, font=FN)
        month_cb.pack(side='left', padx=(0,8))
        years = [str(y) for y in range(now.year - 5, now.year + 4)]
        year_cb = ttk.Combobox(self._period_row, textvariable=self.v_year,
                                values=years, state='readonly', width=8, font=FN)
        year_cb.pack(side='left')

        # Action buttons
        br = tk.Frame(body, bg=C['card']); br.pack(fill='x')
        self._btn_row = br
        self._import_btn = sbtn(br, 'Import Data', self._run, style='primary')
        self._import_btn.pack(side='left', padx=(0,10))
        self._tmpl_btn = sbtn(br, 'Download Template', self._download_template, style='success')
        self._tmpl_btn.pack(side='left')

        # Enable/disable buttons based on selections
        self.v_itype.trace_add('write', self._on_type_change)
        self.v_month.trace_add('write', self._refresh_btns)
        self.v_year.trace_add('write',  self._refresh_btns)
        self.v_file.trace_add('write',  self._refresh_btns)
        self._refresh_btns()

        # ── Import log ──────────────────────────────────────────────────
        tk.Label(self, text='Import Log:', font=FL, bg=C['bg']).pack(
            anchor='w', padx=24, pady=(4,2))
        lf = tk.Frame(self, bg=C['bg'])
        lf.pack(fill='both', expand=True, padx=24, pady=(0,16))
        self.log = tk.Text(lf, font=FM, bg='#1E1E1E', fg='#DCDCDC',
                           height=12, relief='flat', state='disabled')
        sc = ttk.Scrollbar(lf, command=self.log.yview)
        self.log.config(yscrollcommand=sc.set)
        self.log.pack(side='left', fill='both', expand=True)
        sc.pack(side='right', fill='y')

    # ── helpers ─────────────────────────────────────────────────────────

    def _on_type_change(self, *_):
        if self.v_itype.get() == 'Tenant Data':
            self._period_row.pack_forget()
            if self.v_sheet.get().strip() in ('', 'Sheet2'):
                self.v_sheet.set('Tenants')
        else:
            self._period_row.pack(fill='x', pady=(0,14), before=self._btn_row)
            if self.v_sheet.get().strip() == 'Tenants':
                self.v_sheet.set('Sheet2')
        self._refresh_btns()

    def _refresh_btns(self, *_):
        file_ok = bool(self.v_file.get())
        if self.v_itype.get() == 'Tenant Data':
            self._import_btn.config(state='normal' if (EXCEL_OK and file_ok) else 'disabled')
            self._tmpl_btn.config(state='normal'   if EXCEL_OK              else 'disabled')
        else:
            period_ok = bool(self.v_month.get() and self.v_year.get())
            self._import_btn.config(state='normal' if (EXCEL_OK and period_ok and file_ok) else 'disabled')
            self._tmpl_btn.config(state='normal'   if (EXCEL_OK and period_ok)             else 'disabled')

    def _browse(self):
        p = filedialog.askopenfilename(
            filetypes=[('Excel files', '*.xlsx *.xls'), ('All files', '*.*')])
        if p: self.v_file.set(p)

    def _print(self, msg):
        self.log.config(state='normal')
        self.log.insert('end', msg + '\n')
        self.log.see('end')
        self.log.config(state='disabled')
        self.update_idletasks()

    def _get_period(self):
        month = self._MONTHS.index(self.v_month.get()) + 1
        year  = int(self.v_year.get())
        return month, year

    # ── Download Template ────────────────────────────────────────────────

    def _download_template(self):
        if not EXCEL_OK:
            messagebox.showerror('Missing', 'pip install openpyxl'); return
        if self.v_itype.get() == 'Tenant Data':
            self._download_tenant_template()
        else:
            self._download_billing_template()

    def _download_billing_template(self):
        month, year = self._get_period()
        import calendar as cal
        days_in_month = cal.monthrange(year, month)[1]
        month_abbr    = datetime(year, month, 1).strftime('%b')

        tenants = db_tenants()
        if not tenants:
            messagebox.showwarning('No Tenants',
                'No tenants registered. Add tenants first.'); return

        default = f"template_{year}_{month:02d}_{month_abbr}.xlsx"
        path = filedialog.asksaveasfilename(
            defaultextension='.xlsx',
            filetypes=[('Excel', '*.xlsx')],
            initialfile=default)
        if not path: return

        # ── Progress window ──────────────────────────────────────────────
        pw = tk.Toplevel(self)
        pw.title('Generating Template')
        pw.resizable(False, False)
        pw.grab_set()
        pw.configure(bg=C['card'])
        pw.geometry(f'380x120+{self.winfo_rootx()+120}+{self.winfo_rooty()+120}')

        tk.Label(pw, text='Generating template, please wait…',
                 font=FL, bg=C['card']).pack(pady=(18,6))
        pbar = ttk.Progressbar(pw, length=320, mode='determinate', maximum=100)
        pbar.pack(padx=30)
        pct_lbl = tk.Label(pw, text='0%', font=FN, bg=C['card'], fg=C['muted'])
        pct_lbl.pack(pady=4)
        pw.update()

        def set_prog(val):
            pbar['value'] = val
            pct_lbl.config(text=f'{int(val)}%')
            pw.update_idletasks()

        try:
            from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

            HDR_FILL = PatternFill('solid', fgColor='4472C4')
            TOT_FILL = PatternFill('solid', fgColor='D9E1F2')
            ALT_FILL = PatternFill('solid', fgColor='EEF2FF')
            HDR_FONT = Font(bold=True, color='FFFFFF', name='Segoe UI', size=10)
            BOLD_F   = Font(bold=True, name='Segoe UI', size=10)
            NORM_F   = Font(name='Segoe UI', size=10)
            CENTER   = Alignment(horizontal='center', vertical='center', wrap_text=True)
            LEFT_A   = Alignment(horizontal='left',   vertical='center')
            thin     = Side(style='thin', color='BDBDBD')
            BORDER   = Border(left=thin, right=thin, top=thin, bottom=thin)

            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = self.v_sheet.get().strip() or 'Sheet2'

            # ── Row 1: tenant name headers ──────────────────────────────
            # Col A: blank, Col B: 'Date', Col C+: tenant names
            ws.column_dimensions['A'].width = 4
            ws.column_dimensions['B'].width = 12

            date_hdr = ws.cell(1, 2, 'Date')
            date_hdr.font      = BOLD_F
            date_hdr.alignment = CENTER
            date_hdr.border    = BORDER

            n_tenants = len(tenants)
            set_prog(5)

            for idx, t in enumerate(tenants):
                col  = idx + 3
                cell = ws.cell(1, col, t['name'])
                cell.font      = HDR_FONT
                cell.fill      = HDR_FILL
                cell.alignment = CENTER
                cell.border    = BORDER
                ltr = cell.column_letter
                ws.column_dimensions[ltr].width = max(14, len(t['name']) + 2)
                set_prog(5 + 35 * (idx + 1) / n_tenants)

            # ── Rows 2+: one per day, blank kg cells ────────────────────
            DATA_START = 2  # row index in openpyxl (1-based)
            for day in range(1, days_in_month + 1):
                row = DATA_START + day - 1
                date_str  = f'{day:02d}-{month_abbr}'
                date_cell = ws.cell(row, 2, date_str)
                date_cell.font      = NORM_F
                date_cell.alignment = CENTER
                date_cell.border    = BORDER

                fill = ALT_FILL if day % 2 == 0 else None
                for idx in range(n_tenants):
                    col  = idx + 3
                    cell = ws.cell(row, col, None)
                    cell.font      = NORM_F
                    cell.border    = BORDER
                    cell.alignment = CENTER
                    if fill:
                        cell.fill = fill

                set_prog(40 + 45 * day / days_in_month)

            # ── Footer: total kilos row ──────────────────────────────────
            foot_row   = DATA_START + days_in_month
            lbl_cell   = ws.cell(foot_row, 2, 'kilos')
            lbl_cell.font      = BOLD_F
            lbl_cell.alignment = LEFT_A
            lbl_cell.border    = BORDER

            for idx in range(n_tenants):
                col = idx + 3
                ltr = ws.cell(1, col).column_letter
                fc  = ws.cell(foot_row, col)
                fc.value     = f'=SUM({ltr}{DATA_START}:{ltr}{foot_row - 1})'
                fc.font      = BOLD_F
                fc.fill      = TOT_FILL
                fc.alignment = CENTER
                fc.border    = BORDER

            # Freeze the header row
            ws.freeze_panes = 'C2'

            set_prog(95)
            wb.save(path)
            set_prog(100)

        except Exception as ex:
            pw.destroy()
            messagebox.showerror('Error', str(ex))
            return

        pw.destroy()
        if messagebox.askyesno('Done', f'Template saved.\nOpen file?'):
            try: os.startfile(path)
            except: pass

    def _download_tenant_template(self):
        default = 'tenant_template.xlsx'
        path = filedialog.asksaveasfilename(
            defaultextension='.xlsx', filetypes=[('Excel', '*.xlsx')], initialfile=default)
        if not path: return

        from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
        HDR_FILL = PatternFill('solid', fgColor='4472C4')
        HDR_FONT = Font(bold=True, color='FFFFFF', name='Segoe UI', size=10)
        NORM_F   = Font(name='Segoe UI', size=10)
        CENTER   = Alignment(horizontal='center', vertical='center', wrap_text=True)
        thin     = Side(style='thin', color='BDBDBD')
        BORDER   = Border(left=thin, right=thin, top=thin, bottom=thin)

        try:
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = self.v_sheet.get().strip() or 'Tenants'

            for ci, h in enumerate(self._TENANT_HEADERS, 1):
                cell = ws.cell(1, ci, h)
                cell.font = HDR_FONT; cell.fill = HDR_FILL
                cell.alignment = CENTER; cell.border = BORDER
                ws.column_dimensions[cell.column_letter].width = max(16, len(h) + 2)

            # Pre-fill with existing tenants so this doubles as a bulk-edit
            # export — re-importing it will update those tenants in place.
            for ri, t in enumerate(db_tenants(), 2):
                vals = [t['name'], t['type'] or '', t['rate'],
                        'Yes' if t['vat_on'] else 'No', t['vat_pct'],
                        'Yes' if t['wht_on'] else 'No', t['wht_pct'],
                        t['status'] or 'active', t['notes'] or '']
                for ci, v in enumerate(vals, 1):
                    cell = ws.cell(ri, ci, v)
                    cell.font = NORM_F; cell.border = BORDER

            ws.freeze_panes = 'A2'
            wb.save(path)
        except Exception as ex:
            messagebox.showerror('Error', str(ex)); return

        if messagebox.askyesno('Done', 'Template saved.\nOpen file?'):
            try: os.startfile(path)
            except: pass

    # ── Tenant resolution ────────────────────────────────────────────────

    def _resolve_tenant(self, name):
        """Return tenant ID for name. If not in DB, open TenantDialog (1-by-1 path)."""
        row = _q("SELECT id FROM tenants WHERE name=?", (name,), one=True)
        if row:
            return row['id']

        answer = messagebox.askyesno(
            'New Tenant Detected',
            f'"{name}" is not registered in the system yet.\n\n'
            f'Would you like to add this tenant now?',
            parent=self)
        if not answer:
            return None

        result = {'tid': None}

        def on_save():
            saved_name = dlg.v_name.get().strip()
            r = _q("SELECT id FROM tenants WHERE name=?", (saved_name,), one=True)
            if r:
                result['tid'] = r['id']
            self.app.refresh_all()

        dlg = TenantDialog(self, on_save)
        dlg.v_name.set(name)
        self.wait_window(dlg)
        return result['tid']

    def _bulk_choice_dialog(self, unknown_names):
        """Show a dialog asking whether to add all unknown tenants at once or 1-by-1.
        Returns 'all' | 'one' | 'skip'."""
        dlg = tk.Toplevel(self)
        dlg.title('New Tenants Detected')
        dlg.resizable(False, False)
        dlg.grab_set()
        dlg.configure(bg=C['card'])
        dlg.update_idletasks()
        pw, ph = self.winfo_rootx(), self.winfo_rooty()
        dlg.geometry(f'+{pw+80}+{ph+60}')

        result = {'choice': 'skip'}

        tk.Label(dlg, text='New Tenants Detected',
                 font=FL, bg=C['card'], fg=C['text']).pack(padx=24, pady=(20,4), anchor='w')
        tk.Label(dlg,
                 text=f'{len(unknown_names)} tenants in this file are not yet registered:',
                 font=FN, bg=C['card'], fg=C['muted']).pack(padx=24, anchor='w')

        # scrollable name list
        lf = tk.Frame(dlg, bg=C['bg'],
                      highlightbackground=C['border'], highlightthickness=1)
        lf.pack(fill='x', padx=24, pady=(6,4))
        lb = tk.Listbox(lf, font=FS, bg=C['bg'], fg=C['text'],
                        relief='flat', bd=0, height=min(len(unknown_names), 8),
                        selectmode='none', activestyle='none')
        sb = tk.Scrollbar(lf, orient='vertical', command=lb.yview)
        lb.configure(yscrollcommand=sb.set)
        for n in unknown_names:
            lb.insert('end', f'  {n}')
        lb.pack(side='left', fill='both', expand=True)
        if len(unknown_names) > 8:
            sb.pack(side='right', fill='y')

        tk.Label(dlg,
                 text='All tenants added via "Add All" will be set to type: Food Waste.',
                 font=FS, bg=C['card'], fg=C['orange']).pack(padx=24, pady=(2,12), anchor='w')

        bf = tk.Frame(dlg, bg=C['card']); bf.pack(padx=24, pady=(0,20))

        def _choose(c):
            result['choice'] = c; dlg.destroy()

        sbtn(bf, 'Add All  (Food Waste)', lambda: _choose('all'),
             style='primary').pack(side='left', padx=(0,8))
        sbtn(bf, 'Check 1 by 1', lambda: _choose('one'),
             style='muted').pack(side='left', padx=(0,8))
        sbtn(bf, 'Skip All', lambda: _choose('skip'),
             style='danger').pack(side='left')

        self.wait_window(dlg)
        return result['choice']

    # ── Import Data ──────────────────────────────────────────────────────

    def _run(self):
        if not EXCEL_OK: messagebox.showerror('Missing', 'pip install openpyxl'); return
        path = self.v_file.get()
        if not path or not os.path.exists(path):
            messagebox.showwarning('No File', 'Select an Excel file first.'); return
        if self.v_itype.get() == 'Tenant Data':
            self._run_tenant_import()
        else:
            self._run_billing_import()

    def _run_billing_import(self):
        path = self.v_file.get()
        self.log.config(state='normal'); self.log.delete('1.0', 'end')
        self.log.config(state='disabled')
        month, year = self._get_period()
        sheet = self.v_sheet.get().strip() or 'Sheet2'
        try:
            wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        except Exception as ex:
            self._print(f'[ERROR] {ex}'); return
        if sheet not in wb.sheetnames:
            self._print(f'[ERROR] Sheet "{sheet}" not found. '
                        f'Available: {", ".join(wb.sheetnames)}')
            wb.close(); return
        ws   = wb[sheet]
        rows = list(ws.iter_rows(values_only=True))
        wb.close()
        if not rows: self._print('[ERROR] Sheet is empty.'); return
        self._print(f'[OK] Loaded {len(rows)} rows from "{sheet}"')

        def is_brand(v):
            if v is None: return False
            s = str(v).strip()
            return bool(s) and not s.replace('.', '', 1).isdigit()

        header_idx = brand_start = None; brands = []
        best_count = 0
        for ri, row in enumerate(rows[:12]):
            sv = [(ci, str(row[ci]).strip()) for ci in range(2, len(row))
                  if row[ci] is not None and is_brand(row[ci])]
            # Pick the row with the MOST brand-like cells, not just the first
            # row with any text — avoids locking onto a stray title/label row
            # (e.g. a report heading) that happens to have one text cell in col C+.
            if len(sv) >= 2 and len(sv) > best_count:
                header_idx = ri; brand_start = sv[0][0]; brands = sv; best_count = len(sv)

        if header_idx is None:
            self._print('[ERROR] Cannot detect header row (need at least 2 tenant names in col C+).')
            return

        nxt      = rows[header_idx + 1] if header_idx + 1 < len(rows) else []
        existing = {ci for ci, _ in brands}
        extra    = [(ci, str(nxt[ci]).strip()) for ci in range(len(nxt))
                    if ci not in existing and ci >= brand_start
                    and nxt[ci] and is_brand(nxt[ci])]
        brands   = sorted(brands + extra, key=lambda x: x[0])
        self._print(f'[OK] Detected {len(brands)} tenant columns')

        # ── Detect the period actually present in the file's date column ──
        def _raw_month_year(v):
            from datetime import datetime as DT, date as D
            if isinstance(v, DT): return v.month, v.year
            if isinstance(v, D):  return v.month, v.year
            s = str(v).strip()
            for fmt, has_year in (('%d-%b', False), ('%d-%B', False), ('%Y-%m-%d', True),
                                  ('%m/%d/%Y', True), ('%d/%m/%Y', True)):
                try:
                    d = DT.strptime(s, fmt)
                    return d.month, (d.year if has_year else None)
                except: pass
            return None, None

        month_counts, year_counts = Counter(), Counter()
        for row in rows[header_idx + 1:]:
            if not row or len(row) < 2: continue
            m, y = _raw_month_year(row[1])
            if m: month_counts[m] += 1
            if y: year_counts[y] += 1

        if month_counts:
            detected_month = month_counts.most_common(1)[0][0]
            detected_year  = year_counts.most_common(1)[0][0] if year_counts else year
            if detected_month != month or detected_year != year:
                sel_lbl = f'{self._MONTHS[month - 1]} {year}'
                det_lbl = f'{self._MONTHS[detected_month - 1]} {detected_year}'
                choice = messagebox.askyesnocancel(
                    'Period Mismatch',
                    f'The Excel file appears to contain dates for {det_lbl}, but you '
                    f'selected {sel_lbl} in the Period dropdown.\n\n'
                    f'Import as {det_lbl} instead?\n\n'
                    f'Yes = switch to {det_lbl}\nNo = keep {sel_lbl}\nCancel = abort import',
                    parent=self)
                if choice is None:
                    self._print('[CANCELLED] Import aborted — period mismatch.')
                    return
                if choice:
                    month, year = detected_month, detected_year
                    self.v_month.set(self._MONTHS[month - 1])
                    self.v_year.set(str(year))
                    self._print(f'[OK] Switched period to {det_lbl}')

        # ── Resolve tenants: bulk-choice if >3 unknowns ──────────────────
        unknown = [(ci, n) for ci, n in brands
                   if not _q("SELECT id FROM tenants WHERE name=?", (n,), one=True)]

        bulk_mode = None   # None = not applicable; 'all' | 'one' | 'skip'
        if len(unknown) > 3:
            bulk_mode = self._bulk_choice_dialog([n for _, n in unknown])

        bmap = {}
        for ci, name in brands:
            row = _q("SELECT id FROM tenants WHERE name=?", (name,), one=True)
            if row:
                bmap[ci] = row['id']
                self._print(f'    [OK] "{name}"')
                continue

            # New tenant — handle based on bulk_mode
            if bulk_mode == 'all':
                db_save_tenant(None, name, 'Food Waste', None,
                               0.0, False, 12.0, False, 2.0, 'active', '')
                r = _q("SELECT id FROM tenants WHERE name=?", (name,), one=True)
                if r:
                    bmap[ci] = r['id']
                    self._print(f'    [ADDED] "{name}" (Food Waste)')
            elif bulk_mode == 'skip':
                self._print(f'    [SKIP] "{name}" — skipped (bulk skip)')
            else:
                # 1-by-1 (or <3 unknowns — original flow)
                tid = self._resolve_tenant(name)
                if tid is not None:
                    bmap[ci] = tid
                    self._print(f'    [OK] "{name}"')
                else:
                    self._print(f'    [SKIP] "{name}" — skipped')

        if bulk_mode == 'all':
            self.app.refresh_all()

        imported = skipped = 0
        period_prefix = f'{year}-{month:02d}-'  # only import rows for selected month

        def parse_date(v):
            from datetime import datetime as DT, date as D
            if isinstance(v, DT): return v.replace(year=year).strftime('%Y-%m-%d')
            if isinstance(v, D):  return v.replace(year=year).strftime('%Y-%m-%d')
            s = str(v).strip()
            for fmt in ('%d-%b', '%d-%B', '%Y-%m-%d', '%m/%d/%Y', '%d/%m/%Y'):
                try:
                    d = DT.strptime(s, fmt)
                    if d.year == 1900: d = d.replace(year=year)
                    return d.strftime('%Y-%m-%d')
                except: pass
            return None

        # Use +1 (not +2) so the first data row is never skipped
        for row in rows[header_idx + 1:]:
            if not row or len(row) < 2: continue
            dt = parse_date(row[1])
            if not dt: continue
            if not dt.startswith(period_prefix): continue  # skip other months
            for ci, tid in bmap.items():
                if ci >= len(row) or row[ci] is None or str(row[ci]).strip() == '':
                    continue
                try:
                    kg = float(row[ci])
                    if kg > 0:
                        db_upsert(tid, dt, kg); imported += 1
                except: skipped += 1

        month_name = self._MONTHS[month - 1]
        self._print(f'\n[DONE] Imported {imported} kg entries for {month_name} {year}.')
        self._print(f'Skipped {skipped} blank/invalid cells.')
        self._print('Open any tenant and navigate to that month to see the populated data.')
        self._print('Tip: Set each tenant\'s rate, VAT, and WHT to auto-compute billing.')
        self.app.refresh_all()

    def _run_tenant_import(self):
        path = self.v_file.get()
        if not messagebox.askokcancel(
                'Before You Import',
                'Make sure you\'ve downloaded the Tenant Data template and filled in '
                f'the required fields ({", ".join(self._TENANT_REQUIRED)}) before importing.\n\n'
                'Continue with the import?', parent=self):
            return

        self.log.config(state='normal'); self.log.delete('1.0', 'end')
        self.log.config(state='disabled')
        sheet = self.v_sheet.get().strip() or 'Tenants'
        try:
            wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        except Exception as ex:
            self._print(f'[ERROR] {ex}'); return
        if sheet not in wb.sheetnames:
            self._print(f'[ERROR] Sheet "{sheet}" not found. '
                        f'Available: {", ".join(wb.sheetnames)}')
            wb.close(); return
        ws   = wb[sheet]
        rows = list(ws.iter_rows(values_only=True))
        wb.close()
        if not rows: self._print('[ERROR] Sheet is empty.'); return
        self._print(f'[OK] Loaded {len(rows)} rows from "{sheet}"')

        header = [str(h).strip() if h is not None else '' for h in rows[0]]
        col = {}
        for name in self._TENANT_HEADERS:
            try: col[name] = header.index(name)
            except ValueError: col[name] = None

        missing = [h for h in self._TENANT_REQUIRED if col[h] is None]
        if missing:
            self._print(f'[ERROR] Missing required column(s): {", ".join(missing)}')
            self._print('Download the Tenant Data template and use its exact column headers.')
            return

        def cell(row, key, default=None):
            ci = col.get(key)
            if ci is None or ci >= len(row): return default
            v = row[ci]
            return default if v is None else v

        def as_bool(v):
            return str(v).strip().lower() in ('yes', 'y', 'true', '1')

        added = updated = skipped = 0
        unknown_rows = []
        for row in rows[1:]:
            if not row: continue
            name = cell(row, 'Tenant Name')
            name = str(name).strip() if name is not None else ''
            if not name: continue
            existing = _q("SELECT * FROM tenants WHERE name=?", (name,), one=True)
            if not existing:
                unknown_rows.append((name, row))

        bulk_mode = None
        if len(unknown_rows) > 3:
            bulk_mode = self._bulk_choice_dialog([n for n, _ in unknown_rows])

        for row in rows[1:]:
            if not row: continue
            name = cell(row, 'Tenant Name')
            name = str(name).strip() if name is not None else ''
            if not name: continue

            rate_v = cell(row, 'Rate (PHP/KG)')
            try: rate = float(rate_v)
            except (TypeError, ValueError):
                self._print(f'    [SKIP] "{name}" — invalid/missing Rate'); skipped += 1; continue

            typ      = str(cell(row, 'Type', '') or '').strip()
            vat_on   = as_bool(cell(row, 'VAT Enabled (Yes/No)', 'No'))
            wht_on   = as_bool(cell(row, 'WHT Enabled (Yes/No)', 'No'))
            try: vat_pct = float(cell(row, 'VAT %', 12) or 12)
            except (TypeError, ValueError): vat_pct = 12.0
            try: wht_pct = float(cell(row, 'WHT %', 2) or 2)
            except (TypeError, ValueError): wht_pct = 2.0
            status = str(cell(row, 'Status (active/inactive)', 'active') or 'active').strip().lower()
            if status not in ('active', 'inactive'): status = 'active'
            notes  = str(cell(row, 'Notes', '') or '').strip()

            existing = _q("SELECT * FROM tenants WHERE name=?", (name,), one=True)
            if existing:
                db_save_tenant(existing['id'], name, typ, existing['logo_path'],
                               rate, vat_on, vat_pct, wht_on, wht_pct, status, notes)
                self._print(f'    [UPDATED] "{name}"')
                updated += 1
                continue

            if bulk_mode == 'skip':
                self._print(f'    [SKIP] "{name}" — skipped (bulk skip)'); skipped += 1; continue
            if bulk_mode != 'all':
                if not messagebox.askyesno(
                        'New Tenant Detected',
                        f'"{name}" is not registered in the system yet.\n\n'
                        f'Rate: ₱{rate:,.2f} / KG   Type: {typ or "—"}\n'
                        f'VAT: {"On" if vat_on else "Off"} ({vat_pct:.0f}%)   '
                        f'WHT: {"On" if wht_on else "Off"} ({wht_pct:.0f}%)\n\n'
                        f'Add this tenant?', parent=self):
                    self._print(f'    [SKIP] "{name}" — declined'); skipped += 1; continue

            db_save_tenant(None, name, typ, '', rate, vat_on, vat_pct, wht_on, wht_pct, status, notes)
            self._print(f'    [ADDED] "{name}"')
            added += 1

        self._print(f'\n[DONE] Added {added}, updated {updated}, skipped {skipped} tenant row(s).')
        self.app.refresh_all()

    def refresh(self): pass

# ── Settings ──────────────────────────────────────────────────────────

class SettingsPage(BasePage):
    def __init__(self, parent, app):
        super().__init__(parent, app)
        self._hdr  = tk.Frame(self, bg=C['bg'])
        self._hdr.pack(fill='x', padx=24, pady=(20,8))
        self._body = tk.Frame(self, bg=C['bg'])
        self._body.pack(fill='both', expand=True)

    def refresh(self):
        if not getattr(self, '_built', False):
            self._show_main()
            self._built = True

    # ── Main view ────────────────────────────────────────────────────

    def _show_main(self):
        for w in self._hdr.winfo_children():  w.destroy()
        for w in self._body.winfo_children(): w.destroy()
        tk.Label(self._hdr, text='Settings', font=FT, bg=C['bg']).pack(side='left')

        sf = ScrollableFrame(self._body, bg=C['bg'])
        sf.pack(fill='both', expand=True)
        sf.activate_scroll()
        si = sf.inner

        # ── Appearance ──
        ac = tk.Frame(si, bg=C['card'], padx=20, pady=16,
                      highlightbackground=C['border'], highlightthickness=1)
        ac.pack(fill='x', padx=24, pady=(0,14))
        tk.Label(ac, text='Appearance', font=FL, bg=C['card'], fg=C['muted']).pack(anchor='w')
        tk.Frame(ac, height=1, bg=C['border']).pack(fill='x', pady=8)

        tr = tk.Frame(ac, bg=C['card']); tr.pack(fill='x', pady=4)
        tk.Label(tr, text='Theme:', font=FL, bg=C['card'], width=10, anchor='w').pack(side='left')
        self._v_theme = tk.StringVar(value=get_setting('theme', 'light'))
        for val, lbl in [('light', 'Light'), ('dark', 'Dark')]:
            tk.Radiobutton(tr, text=lbl, variable=self._v_theme, value=val,
                           font=FN, bg=C['card'], activebackground=C['card'],
                           selectcolor=C['card']).pack(side='left', padx=(8,14))

        tk.Label(ac, text='Theme change takes effect after restarting the app.',
                 font=FS, bg=C['card'], fg=C['muted']).pack(anchor='w', pady=(4,0))
        sbtn(ac, 'Save Theme', self._save_theme, style='success').pack(anchor='w', pady=(8,0))

        # ── PDF Document ──
        pc = tk.Frame(si, bg=C['card'], padx=20, pady=16,
                      highlightbackground=C['border'], highlightthickness=1)
        pc.pack(fill='x', padx=24)
        tk.Label(pc, text='PDF Document', font=FL, bg=C['card'], fg=C['muted']).pack(anchor='w')
        tk.Frame(pc, height=1, bg=C['border']).pack(fill='x', pady=8)
        tk.Label(pc,
                 text='Customize the company header and bank accounts that appear on every '
                      'Statement of Account PDF generated from tenant pages.',
                 font=FN, bg=C['card'], fg=C['muted'], wraplength=500, justify='left').pack(anchor='w', pady=(0,10))
        sbtn(pc, 'Edit PDF Template', self._show_pdf_tmpl).pack(anchor='w')

    def _save_theme(self):
        set_setting('theme', self._v_theme.get())
        messagebox.showinfo('Theme Saved',
            f'Theme set to "{self._v_theme.get().capitalize()}".\n'
            'Restart the app for the change to take effect.', parent=self)

    # ── PDF Template sub-view ─────────────────────────────────────────

    def _show_pdf_tmpl(self):
        for w in self._hdr.winfo_children():  w.destroy()
        for w in self._body.winfo_children(): w.destroy()
        sbtn(self._hdr, '← Back', self._show_main, style='muted').pack(side='left')
        tk.Label(self._hdr, text='  PDF Template', font=FT, bg=C['bg']).pack(side='left')

        sf = ScrollableFrame(self._body, bg=C['bg'])
        sf.pack(fill='both', expand=True)
        sf.activate_scroll()
        si = sf.inner

        # ── Company Information ──
        ci = tk.Frame(si, bg=C['card'], padx=20, pady=16,
                      highlightbackground=C['border'], highlightthickness=1)
        ci.pack(fill='x', padx=24, pady=(0,14))
        tk.Label(ci, text='Company Information', font=FL, bg=C['card'], fg=C['muted']).pack(anchor='w')
        tk.Frame(ci, height=1, bg=C['border']).pack(fill='x', pady=(8,4))
        tk.Label(ci, text='These values are printed at the top of every PDF statement.',
                 font=FS, bg=C['card'], fg=C['muted']).pack(anchor='w', pady=(0,8))

        self._v_name  = tk.StringVar(value=get_setting('company_name',   ''))
        self._v_addr  = tk.StringVar(value=get_setting('company_address', ''))
        self._v_phone = tk.StringVar(value=get_setting('company_phone',   ''))
        for lbl, var, width in [('Company Name:', self._v_name, 46),
                                 ('Address:',      self._v_addr, 56),
                                 ('Phone:',        self._v_phone, 28)]:
            row = tk.Frame(ci, bg=C['card']); row.pack(fill='x', pady=3)
            tk.Label(row, text=lbl, font=FL, bg=C['card'],
                     width=16, anchor='e').pack(side='left')
            tk.Entry(row, textvariable=var, font=FN, width=width,
                     relief='solid', bd=1).pack(side='left', padx=8)
        sbtn(ci, 'Save Company Info', self._save_company, style='success').pack(anchor='w', pady=(12,0))

        # ── Bank Accounts ──
        ba = tk.Frame(si, bg=C['card'], padx=20, pady=16,
                      highlightbackground=C['border'], highlightthickness=1)
        ba.pack(fill='x', padx=24, pady=(0,14))
        bh = tk.Frame(ba, bg=C['card']); bh.pack(fill='x')
        tk.Label(bh, text='Bank Accounts', font=FL,
                 bg=C['card'], fg=C['muted']).pack(side='left')
        sbtn(bh, 'Delete Selected', self._del_bank, style='danger').pack(side='right')
        sbtn(bh, '+ Add Bank',      self._add_bank).pack(side='right', padx=(0,6))
        tk.Frame(ba, height=1, bg=C['border']).pack(fill='x', pady=8)
        tk.Label(ba, text='These bank accounts are listed under Payment Options in every PDF.',
                 font=FS, bg=C['card'], fg=C['muted']).pack(anchor='w', pady=(0,6))
        cols = ('Bank', 'Account Name', 'Account Number')
        self._btree = ttk.Treeview(ba, columns=cols, show='headings', height=6)
        for col, cw in zip(cols, (130, 230, 160)):
            self._btree.heading(col, text=col, anchor='w')
            self._btree.column(col, width=cw, anchor='w')
        self._btree.pack(fill='x')
        self._load_banks()

        # ── Sample PDF Preview ──
        pv = tk.Frame(si, bg=C['card'], padx=20, pady=16,
                      highlightbackground=C['border'], highlightthickness=1)
        pv.pack(fill='x', padx=24, pady=(0,14))
        tk.Label(pv, text='Sample PDF', font=FL, bg=C['card'], fg=C['muted']).pack(anchor='w')
        tk.Frame(pv, height=1, bg=C['border']).pack(fill='x', pady=8)
        tk.Label(pv,
                 text='Preview the complete PDF layout. The company header reflects your '
                      'current saved settings. Payment options and billing data are populated '
                      'with fixed sample values so every section of the document is visible.',
                 font=FS, bg=C['card'], fg=C['muted'], wraplength=500, justify='left').pack(anchor='w', pady=(0,10))
        sbtn(pv, 'View / Download Sample PDF', self._preview_pdf, style='primary').pack(anchor='w')

    def _preview_pdf(self):
        if not PDF_OK:
            messagebox.showerror('Missing Library',
                                 'reportlab is not installed.\nRun: pip install reportlab',
                                 parent=self)
            return

        import tempfile

        # ── Static sample data (always the same so layout is predictable) ──

        # Fixed month: April 2026 (30 days)
        YEAR, MONTH = 2026, 4

        # Static tenant — VAT + WHT both on so every footer row is visible
        sample_tenant = {
            'name':    'Sample Tenant',
            'type':    'Food Waste',
            'rate':    8.0,
            'vat_on':  True,  'vat_pct': 12.0,
            'wht_on':  True,  'wht_pct': 2.0,
        }

        # Kg per day (index 0 = day 1).  Empty days stay 0.
        KG_MAP = {6: 65, 13: 64, 20: 65, 27: 30}
        days = calendar.monthrange(YEAR, MONTH)[1]
        sample_data = [
            {'dt': f"{YEAR}-{MONTH:02d}-{d:02d}", 'kg': float(KG_MAP.get(d, 0)), 'id': None}
            for d in range(1, days + 1)
        ]

        # Static bank accounts — always shown so Payment Options section is fully visible
        static_banks = [
            {'bank': 'BDO',    'acct_name': 'West to East Hauling Service', 'acct_num': '004848019224'},
            {'bank': 'PSBANK', 'acct_name': 'Sample Account Name',          'acct_num': '182331000368'},
            {'bank': 'BPI',    'acct_name': 'Sample Account Name',          'acct_num': '0039521253'},
            {'bank': 'GCASH',  'acct_name': 'Sample Account Name',          'acct_num': '09178062785'},
        ]

        tmp = tempfile.NamedTemporaryFile(suffix='.pdf', delete=False, prefix='billing_preview_')
        tmp_path = tmp.name
        tmp.close()

        # Header (company name/address/phone) is read live from settings inside generate_pdf
        ok, result = generate_pdf(sample_tenant, YEAR, MONTH, sample_data,
                                  tmp_path, banks=static_banks)
        if ok:
            try:
                os.startfile(tmp_path)
            except Exception:
                messagebox.showinfo('PDF Saved',
                                    f'Sample PDF saved to:\n{tmp_path}', parent=self)
        else:
            messagebox.showerror('Error', result, parent=self)

    def _save_company(self):
        set_setting('company_name',    self._v_name.get().strip())
        set_setting('company_address', self._v_addr.get().strip())
        set_setting('company_phone',   self._v_phone.get().strip())
        messagebox.showinfo('Saved', 'Company info saved.', parent=self)

    def _load_banks(self):
        self._btree.delete(*self._btree.get_children())
        for b in db_banks():
            self._btree.insert('', 'end', iid=str(b['id']),
                               values=(b['bank'], b['acct_name'], b['acct_num']))

    def _add_bank(self):
        dlg = tk.Toplevel(self); dlg.title('Add Bank Account')
        dlg.resizable(False, False); dlg.grab_set(); dlg.configure(bg=C['bg'])
        vb = tk.StringVar(); va = tk.StringVar(); vn = tk.StringVar()
        for lbl, var in [('Bank Name:', vb), ('Account Name:', va), ('Account Number:', vn)]:
            r = tk.Frame(dlg, bg=C['bg']); r.pack(fill='x', padx=20, pady=4)
            tk.Label(r, text=lbl, font=FL, bg=C['bg'], width=16, anchor='e').pack(side='left')
            tk.Entry(r, textvariable=var, font=FN, width=28,
                     relief='solid', bd=1).pack(side='left', padx=6)
        brow = tk.Frame(dlg, bg=C['bg']); brow.pack(pady=10)
        def _save():
            if not vb.get().strip():
                messagebox.showwarning('Required', 'Bank name required.', parent=dlg); return
            db_add_bank(vb.get().strip(), va.get().strip(), vn.get().strip())
            self._load_banks(); dlg.destroy()
        sbtn(brow, 'Cancel', dlg.destroy, style='muted').pack(side='left', padx=4)
        sbtn(brow, 'Save',   _save,       style='success').pack(side='left', padx=4)

    def _del_bank(self):
        sel = self._btree.selection()
        if not sel:
            messagebox.showinfo('Select', 'Select a bank account to delete.', parent=self); return
        if messagebox.askyesno('Confirm', 'Delete this bank account?', parent=self):
            db_del_bank(int(sel[0])); self._load_banks()

# ═══════════════════════════ MAIN APP ════════════════════════════════

APP_NAME   = 'Waste Ledger Management'
LOADER_BG  = '#081810'
LOADER_FG  = '#22C55E'
LOADER_DIM = '#6B8F71'

def _resource(rel):
    """Resolve bundled resource path — works in dev and PyInstaller --onefile."""
    base = getattr(sys, '_MEIPASS', os.path.dirname(os.path.abspath(__file__)))
    return os.path.join(base, rel)

_LOGO_PATH = _resource(os.path.join('assets', 'application-logo-v2.png'))

# ── Startup splash ────────────────────────────────────────────────────

class SplashScreen(tk.Toplevel):
    W, H = 340, 480

    def __init__(self, root, on_done):
        super().__init__(root)
        self.overrideredirect(True)
        self.attributes('-topmost', True)
        sw = self.winfo_screenwidth(); sh = self.winfo_screenheight()
        self.geometry(f'{self.W}x{self.H}+{(sw-self.W)//2}+{(sh-self.H)//2}')
        self.configure(bg=LOADER_BG)
        self._on_done = on_done
        self._build()
        self.after(120, lambda: self._animate(0, 55))

    def _build(self):
        tk.Frame(self, bg=LOADER_BG, height=44).pack()

        if PIL_OK and os.path.exists(_LOGO_PATH):
            try:
                img = Image.open(_LOGO_PATH).resize((118, 118), Image.LANCZOS)
                self._sp_img = ImageTk.PhotoImage(img)
                tk.Label(self, image=self._sp_img, bg=LOADER_BG).pack()
            except Exception: pass

        tk.Frame(self, bg=LOADER_BG, height=22).pack()
        tk.Label(self, text='WASTE LEDGER', font=('Segoe UI', 21, 'bold'),
                 bg=LOADER_BG, fg=LOADER_FG).pack()
        tk.Label(self, text='MANAGEMENT', font=('Segoe UI', 12, 'bold'),
                 bg=LOADER_BG, fg='#FFFFFF').pack()
        tk.Frame(self, bg=LOADER_BG, height=8).pack()
        tk.Label(self, text='Tracking waste.  Creating value.',
                 font=('Segoe UI', 9), bg=LOADER_BG, fg=LOADER_DIM).pack()

        tk.Frame(self, bg=LOADER_BG).pack(expand=True, fill='both')

        bot = tk.Frame(self, bg=LOADER_BG)
        bot.pack(fill='x', padx=38, pady=(0, 40))
        self._lbl = tk.Label(bot, text='LOADING...', font=('Segoe UI', 8, 'bold'),
                             bg=LOADER_BG, fg=LOADER_FG)
        self._lbl.pack(anchor='w', pady=(0, 6))
        track = tk.Frame(bot, bg='#1A3A20', height=5)
        track.pack(fill='x'); track.pack_propagate(False)
        self._bar = tk.Frame(track, bg=LOADER_FG, height=5)
        self._bar.place(x=0, y=0, relheight=1, relwidth=0)

    def _animate(self, step, total):
        self._bar.place_configure(relwidth=step / total)
        if step < total:
            self.after(28, lambda: self._animate(step + 1, total))
        else:
            self.after(200, self._finish)

    def _finish(self):
        self.destroy()
        self._on_done()


# ── Tab / window transition overlay ──────────────────────────────────

class LoaderOverlay(tk.Frame):

    def __init__(self, parent):
        super().__init__(parent, bg=LOADER_BG)
        self._anim_id = None
        self._build()
        self.lower()

    def _build(self):
        tk.Frame(self, bg=LOADER_BG).pack(expand=True, fill='both')

        mid = tk.Frame(self, bg=LOADER_BG); mid.pack()
        if PIL_OK and os.path.exists(_LOGO_PATH):
            try:
                img = Image.open(_LOGO_PATH).resize((72, 72), Image.LANCZOS)
                self._ov_img = ImageTk.PhotoImage(img)
                tk.Label(mid, image=self._ov_img, bg=LOADER_BG).pack(pady=(0, 14))
            except Exception: pass
        tk.Label(mid, text='WASTE LEDGER', font=('Segoe UI', 15, 'bold'),
                 bg=LOADER_BG, fg=LOADER_FG).pack()
        tk.Label(mid, text='MANAGEMENT', font=('Segoe UI', 9, 'bold'),
                 bg=LOADER_BG, fg='#FFFFFF').pack()

        tk.Frame(self, bg=LOADER_BG).pack(expand=True, fill='both')

        bot = tk.Frame(self, bg=LOADER_BG)
        bot.pack(fill='x', padx=80, pady=(0, 52))
        self._lbl = tk.Label(bot, text='LOADING...', font=('Segoe UI', 8, 'bold'),
                              bg=LOADER_BG, fg=LOADER_FG)
        self._lbl.pack(anchor='w', pady=(0, 5))
        track = tk.Frame(bot, bg='#1A3A20', height=4)
        track.pack(fill='x'); track.pack_propagate(False)
        self._bar = tk.Frame(track, bg=LOADER_FG, height=4)
        self._bar.place(x=0, y=0, relheight=1, relwidth=0)

    def show(self, callback):
        if self._anim_id:
            try: self.after_cancel(self._anim_id)
            except Exception: pass
            self._anim_id = None
        self._bar.place_configure(relwidth=0)
        self.lift()
        self.update_idletasks()
        self._animate(callback, 0, 22)

    def _animate(self, callback, step, total):
        self._bar.place_configure(relwidth=step / total)
        if step < total:
            self._anim_id = self.after(16, lambda: self._animate(callback, step + 1, total))
        else:
            self._anim_id = self.after(30, lambda: self._finish(callback))

    def _finish(self, callback):
        self.lower()
        self._anim_id = None
        callback()


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.withdraw()                        # hidden until splash done
        self.title(APP_NAME); self.geometry('1240x780')
        self.minsize(980, 640); self.configure(bg=C['bg'])
        self._set_icon()
        _db_guard(self)                        # DB protection check
        style = ttk.Style(self); style.theme_use('clam')
        style.configure('Treeview', font=FN, rowheight=26, background=C['card'],
                        fieldbackground=C['card'], foreground=C['text'])
        style.configure('Treeview.Heading', font=FL, background=C['logo_bg'],
                        foreground=C['text'], relief='flat')
        style.map('Treeview', background=[('selected',C['accent'])], foreground=[('selected','white')])
        self._build()
        SplashScreen(self, self._on_splash_done)

    def _on_splash_done(self):
        self.deiconify()
        # Navigate directly without overlay for first show
        self._active = 'dashboard'
        self._nbtn['dashboard'].config(bg=C['sidebar_a'])
        self._pages['dashboard'].lift()
        self._pages['dashboard']._refresh_if_dirty()

    def _set_icon(self):
        if not PIL_OK or not os.path.exists(_LOGO_PATH):
            return
        try:
            img = Image.open(_LOGO_PATH).resize((64, 64), Image.LANCZOS)
            self._app_icon = ImageTk.PhotoImage(img)
            self.iconphoto(True, self._app_icon)
        except Exception:
            pass

    def _build(self):
        sb = tk.Frame(self, bg=C['sidebar'], width=210)
        sb.pack(side='left', fill='y'); sb.pack_propagate(False)

        # sidebar logo + name
        brand = tk.Frame(sb, bg=C['sidebar'])
        brand.pack(fill='x', pady=(14, 10))
        if PIL_OK and os.path.exists(_LOGO_PATH):
            try:
                img = Image.open(_LOGO_PATH).resize((40, 40), Image.LANCZOS)
                self._sidebar_icon = ImageTk.PhotoImage(img)
                tk.Label(brand, image=self._sidebar_icon,
                         bg=C['sidebar']).pack()
            except Exception:
                pass
        tk.Label(brand, text=APP_NAME, font=('Segoe UI', 13, 'bold'),
                 bg=C['sidebar'], fg='white',
                 wraplength=180, justify='center').pack(padx=10)
        tk.Frame(sb, height=1, bg=C['sidebar_h']).pack(fill='x')
        self._nbtn = {}; self._active = None
        for key, lbl in [('dashboard','  Dashboard'),('tenants','  Tenants'),
                          ('import','  Import Excel'),('settings','  Settings')]:
            b = tk.Button(sb, text=lbl, font=FN, bg=C['sidebar'], fg='white',
                          relief='flat', anchor='w', padx=18, pady=11, cursor='hand2',
                          command=lambda k=key: self._nav(k))
            b.pack(fill='x')
            b.bind('<Enter>', lambda e,btn=b,k=key: btn.config(bg=C['sidebar_h']) if self._active!=k else None)
            b.bind('<Leave>', lambda e,btn=b,k=key: btn.config(bg=C['sidebar_a'] if self._active==k else C['sidebar']))
            self._nbtn[key] = b
        tk.Label(sb, text='v3.0', font=FS, bg=C['sidebar'], fg='#7986CB').pack(side='bottom', pady=8)

        cont = tk.Frame(self, bg=C['bg']); cont.pack(side='left', fill='both', expand=True)
        self._pages = {}
        for Cls, key in [(DashboardPage,'dashboard'),(TenantsPage,'tenants'),
                         (ImportPage,'import'),(SettingsPage,'settings')]:
            p = Cls(cont, self); p.place(relwidth=1, relheight=1)
            self._pages[key] = p
        self._detail = TenantDetailPage(cont, self)
        self._detail.place(relwidth=1, relheight=1)
        self._detail.lower()
        # Overlay sits above all pages
        self._overlay = LoaderOverlay(cont)
        self._overlay.place(relwidth=1, relheight=1)

    def _nav(self, key):
        if self._active in self._nbtn:
            self._nbtn[self._active].config(bg=C['sidebar'])
        self._active = key
        self._nbtn[key].config(bg=C['sidebar_a'])
        self._detail.lower()
        for p in self._pages.values(): p.lower()

        def _show():
            self._pages[key].lift()
            self._pages[key]._refresh_if_dirty()

        self._overlay.show(_show)

    def open_tenant(self, tid):
        for p in self._pages.values(): p.lower()

        def _show():
            self._detail.lift()
            self._detail.load(tid)

        self._overlay.show(_show)

    def show_tenants(self):
        self._nav('tenants')

    def refresh_tenants(self):
        p = self._pages['tenants']
        if self._active == 'tenants':
            p.refresh()
        else:
            p.mark_dirty()

    def refresh_dash(self):
        p = self._pages['dashboard']
        if self._active == 'dashboard':
            p.refresh()
            p._dirty = False
        else:
            p.mark_dirty()

    def refresh_all(self):
        for k, p in self._pages.items():
            if k == self._active:
                p.refresh()
                p._dirty = False
            else:
                p.mark_dirty()

if __name__ == '__main__':
    init_db()
    apply_theme()
    App().mainloop()
