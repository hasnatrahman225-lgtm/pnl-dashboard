"""
Automated P&L Dashboard Sync Script
Author: Antigravity AI
Updated with dynamic Price Master mapping, supporting:
  - Cash
  - Cash EMI @13.75% 12M
  - CC @5% 29M
  - CC @5% 24M
  - CNC @8% 29M
  - CNC @13.75% 60/72M
"""

import os
import sys
import time
import json
import datetime
import openpyxl
from decimal import Decimal, ROUND_HALF_UP

def excel_round(val, decimals=-3):
    factor = Decimal(10 ** (-decimals))
    d = Decimal(str(val))
    return float((d / factor).quantize(Decimal('1'), rounding=ROUND_HALF_UP) * factor)

# Watcher logger to persist auto-sync events to sync_watcher.log
if '--watch' in sys.argv:
    class FileLogger(object):
        def __init__(self, filename):
            self.terminal = sys.stdout
            self.log = open(filename, 'a', encoding='utf-8')
        def write(self, message):
            if self.terminal:
                try: self.terminal.write(message)
                except: pass
            try:
                self.log.write(message)
                self.log.flush()
            except: pass
        def flush(self):
            if self.terminal:
                try: self.terminal.flush()
                except: pass
            try: self.log.flush()
            except: pass
    log_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'sync_watcher.log')
    sys.stdout = FileLogger(log_path)
    sys.stderr = sys.stdout

EXCEL_FILE = 'HeadOffice_Master_PnL.xlsx'
EXCEL_PASSWORD = '6928'

DASHBOARD_CONFIG = [
    {
        'scope': 'National',
        'title': 'National - Package & Price P&L Dashboard',
        'file': 'National - Package & Price P&L Dashboard.html',
        'national': True
    },
    {
        'scope': 'Div-1',
        'title': 'Div-1 - Package & Price P&L Dashboard',
        'file': 'Div-1 - Package & Price P&L Dashboard.html',
        'national': False
    },
    {
        'scope': 'Div-2',
        'title': 'Div-2 - Package & Price P&L Dashboard',
        'file': 'Div-2 - Package & Price P&L Dashboard.html',
        'national': False
    },
    {
        'scope': 'Div-3',
        'title': 'Div-3 - Package & Price P&L Dashboard',
        'file': 'Div-3 - Package & Price P&L Dashboard.html',
        'national': False
    },
    {
        'scope': 'Rig-1',
        'title': 'Rig-1 - Package & Price P&L Dashboard',
        'file': 'Rig-1 - Package & Price P&L Dashboard.html',
        'national': False
    }
]

MONTH_NAMES = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec']

def parse_excel():
    if not os.path.exists(EXCEL_FILE):
        raise FileNotFoundError(f"Excel file not found: {EXCEL_FILE}")
    
    # Load workbook data (with fallback copy if Excel has it locked)
    try:
        wb = openpyxl.load_workbook(EXCEL_FILE, data_only=True)
    except PermissionError:
        temp_read = '_temp_sync_read.xlsx'
        import subprocess
        subprocess.run(['powershell', '-Command', f'Copy-Item -LiteralPath "{EXCEL_FILE}" -Destination "{temp_read}" -Force'], check=True)
        wb = openpyxl.load_workbook(temp_read, data_only=True)
        try:
            os.remove(temp_read)
        except:
            pass
    
    # Read Assumptions
    as_sheet = wb['Assumptions']
    ve_support = float(as_sheet['C6'].value or 0)
    dealer_comm = float(as_sheet['C7'].value or 0)
    regi_gain_mult = float(as_sheet['C19'].value or 0)
    
    package_names = []
    package_groups = []
    for r in range(24, 40):
        pname = as_sheet.cell(r, 1).value
        pgroup = as_sheet.cell(r, 2).value
        if pname:
            package_names.append(str(pname).strip())
            package_groups.append(str(pgroup).strip() if pgroup else '')
            
    # Read Price Master dynamically
    pm = wb['Price Master']
    header_map = {}
    for c in range(1, pm.max_column + 1):
        h = str(pm.cell(5, c).value or '').strip()
        if h:
            header_map[h] = c
            
    def get_col_by_keyword(keywords, default_col):
        for k, col in header_map.items():
            if all(kw.lower() in k.lower() for kw in keywords):
                return col
        return default_col
        
    prop_cash_col = get_col_by_keyword(['proposed cash'], 7)
    cash_diff_col = get_col_by_keyword(['cash diff'], 9)
    dp_credit_col = get_col_by_keyword(['dp', 'cc'], 10)
    dp_cashemi_col = get_col_by_keyword(['cash emi dp'], 11)
    regi_col = get_col_by_keyword(['regi'], 29)
    
    price_master = {}
    for r in range(6, 29):
        model = pm.cell(r, 3).value
        if not model:
            continue
        model = str(model).strip()
        
        # Read base numbers from Price Master row r
        pres_cash = float(pm.cell(r, 5).value or 0) # Col E: Present Cash
        prop_retail = float(pm.cell(r, 6).value or 0) # Col F: Proposed Retail
        prop_cash = float(pm.cell(r, 7).value or 0) # Col G: Proposed Cash
        dp_credit = float(pm.cell(r, dp_credit_col).value or 0) # Col J: DP (CC & CNC)
        try:
            dp_cashemi = float(pm.cell(r, dp_cashemi_col).value or 0)
        except:
            dp_cashemi = 0.0
        if dp_cashemi <= 0.0 and pres_cash > 0:
            dp_cashemi = pres_cash * 0.40

        # Build prices for each package dynamically
        pkg_prices = {}
        for pkg in package_names:
            col_target = None
            if 'cash emi' in pkg.lower():
                col_target = get_col_by_keyword(['price', 'cash emi'], 17)
            elif pkg.lower() == 'cash':
                col_target = prop_cash_col
            elif '5%' in pkg and '24' in pkg:
                col_target = get_col_by_keyword(['5%', '24'], 14)
            elif '5%' in pkg:
                col_target = get_col_by_keyword(['5%', '29'], 13)
            elif '8%' in pkg:
                col_target = get_col_by_keyword(['8%'], 15)
            elif '9%' in pkg or '36' in pkg:
                col_target = get_col_by_keyword(['9%'], None)
            elif '7%' in pkg or '35' in pkg:
                col_target = get_col_by_keyword(['7%'], None) or get_col_by_keyword(['35'], 31)
            elif '13.75%' in pkg or '60' in pkg:
                col_target = get_col_by_keyword(['13.75%', '60'], 16)
                
            val = 0.0
            if col_target:
                try:
                    val = float(pm.cell(r, col_target).value or 0)
                except:
                    val = 0.0

            # Dynamic formula calculation fallback if cell has no pre-cached value
            if val <= 0.0:
                pkg_l = pkg.lower()
                if pkg_l == 'cash':
                    val = prop_cash
                elif 'cash emi' in pkg_l:
                    if pres_cash > 0:
                        val = (pres_cash - dp_cashemi) * 0.1375 + pres_cash
                elif '5%' in pkg_l and '24' in pkg_l:
                    if prop_retail > 0:
                        val = excel_round(((prop_retail - dp_credit) * 0.05 / 12.0 * 24.0) + prop_retail, -3)
                elif '5%' in pkg_l:
                    if prop_retail > 0:
                        val = excel_round(((prop_retail - dp_credit) * 0.05 / 12.0 * 29.0) + prop_retail, -3)
                elif '8%' in pkg_l:
                    if prop_retail > 0:
                        val = excel_round(((prop_retail - dp_credit) * 0.08 / 12.0 * 29.0) + prop_retail, -3)
                elif '9%' in pkg_l or '36' in pkg_l:
                    if prop_retail > 0:
                        val = excel_round(((prop_retail - dp_credit) * 0.09 / 12.0 * 36.0) + prop_retail, -3)
                elif '7%' in pkg_l or '35' in pkg_l:
                    if prop_retail > 0:
                        val = excel_round(((prop_retail - dp_credit) * 0.07 / 12.0 * 35.0) + prop_retail, -3)
                elif '13.75%' in pkg_l or '60' in pkg_l:
                    if prop_retail > 0:
                        val = ((prop_retail - dp_credit) * 0.1375 / 12.0 * 60.0) + prop_retail

            pkg_prices[pkg] = val
            
        price_master[model] = {
            'sg': str(pm.cell(r, 1).value or '').strip(),
            'pres_cash': pres_cash,
            'cd': float(pm.cell(r, cash_diff_col).value or 0),
            'rg': float(pm.cell(r, regi_col).value or 0),
            'pkg_prices': pkg_prices,
            'dce': dp_cashemi,
            'dcc': dp_credit
        }
            
    # Read Area & Units
    au = wb['Area & Units']
    unit_employees = {}
    for r in range(5, 401):
        u = au.cell(r, 3).value
        if u:
            unit_employees[str(u).strip()] = str(au.cell(r, 5).value or '').strip()
            
    all_rows = []
    for sname in wb.sheetnames:
        if not sname.endswith(' Data'):
            continue
        dv = sname[:-5]
        ws = wb[sname]
        
        h7 = str(ws.cell(4, 7).value or '').lower()
        if 'actual' in h7:
            ap_col, adp_col = 7, 8
            tn_col, dc_col, ac_col, rg_col = 9, 10, 11, 12
            area_col, unit_col = 26, 27
        else:
            ap_col, adp_col = 9, 10
            tn_col, dc_col, ac_col, rg_col = 11, 12, 13, 14
            area_col, unit_col = 31, 32
        
        for r in range(6, 1006):
            md_val = ws.cell(r, 4).value
            pk_val = ws.cell(r, 5).value
            q_val = ws.cell(r, 6).value
            
            if not md_val or not pk_val:
                continue
                
            md = str(md_val).strip()
            pk = str(pk_val).strip()
            
            try:
                q = float(q_val) if q_val is not None else 0
            except:
                q = 0
                
            pk_canonical = next((p for p in package_names if p.lower() == pk.lower()), None)
            if not pk_canonical or md not in price_master or q <= 0:
                continue
                
            pk = pk_canonical
            pi = package_names.index(pk)
            pm_data = price_master[md]
            pkg_group = package_groups[pi]
            
            dt_val = ws.cell(r, 1).value
            m_str = 'n/a'
            if isinstance(dt_val, datetime.datetime) or isinstance(dt_val, datetime.date):
                m_str = dt_val.strftime('%b-%y')
            elif isinstance(dt_val, str) and dt_val.strip():
                m_str = dt_val.strip()
                
            ap = float(ws.cell(r, ap_col).value or 0)
            adp = float(ws.cell(r, adp_col).value or 0)
            dp = pm_data['pkg_prices'].get(pk, 0.0)
            
            tenure_val = ''
            t_raw = ws.cell(r, tn_col).value
            if t_raw is not None:
                tenure_val = str(t_raw).strip()
                
            try:
                dc_amt = float(ws.cell(r, dc_col).value or 0)
            except:
                dc_amt = 0.0
            try:
                ac_amt = float(ws.cell(r, ac_col).value or 0)
            except:
                ac_amt = 0.0
            try:
                rg_amt = float(ws.cell(r, rg_col).value or 0)
            except:
                rg_amt = 0.0
            
            if pkg_group == 'Cash':
                ddp = 0.0
                adp = 0.0
            elif pkg_group == 'Cash EMI':
                ddp = pm_data['dce']
            else:
                ddp = pm_data['dcc']
                
            # Cash Loss, VECV Support & Price Variance Rule:
            # For Cash: Loss below Present Cash is Cash Loss (negative), exactly covered by VECV Support (positive).
            # Price Variance for Cash is 0 (or gain if sold above Present Cash).
            pres_cash = pm_data.get('pres_cash', 0.0)
            if pkg_group == 'Cash':
                cash_loss_val = (pres_cash - ap) if (pres_cash and ap and ap < pres_cash) else 0.0
                cl = -q * cash_loss_val
                vc = q * cash_loss_val
                pv = 0.0  # Price variance is STRICTLY for installment/credit (kisti) vehicles only!
            else:
                cl = 0.0
                vc = 0.0
                # Installment / credit package price variance: Loss if SP < DP, Gain/Lav if SP > DP
                pv = q * (ap - dp) if ap and dp else 0.0
                
            rg = q * rg_amt if rg_amt > 0 else 0
            dc_cost = -q * dc_amt if dc_amt > 0 else 0
            ac_cost = -q * ac_amt if ac_amt > 0 else 0
            dc_saved = q * (dealer_comm - dc_amt)
            
            net = cl + rg + pv + vc + dc_saved + ac_cost
            
            all_rows.append({
                'd': dv,
                'a': str(ws.cell(r, area_col).value or '(no area)').strip(),
                'u': str(ws.cell(r, unit_col).value or '(no unit)').strip(),
                'm': m_str,
                'c': str(ws.cell(r, 3).value or '').strip(),
                'ch': str(ws.cell(r, 2).value or '').strip(),
                'md': md,
                'pk': pk,
                'tn': tenure_val,
                'sg': pm_data['sg'],
                'q': int(q),
                'dp': dp,
                'ap': ap,
                'ddp': ddp,
                'adp': adp,
                'cl': cl,
                'rg': rg,
                'pv': pv,
                'vc': vc,
                'dc': dc_saved,
                'dc_cost': dc_cost,
                'ac': ac_cost,
                'net': net
            })
            
    return all_rows, unit_employees

def build_html_page(title, scope, is_national, rows, emp_map):
    bd_tz = datetime.timezone(datetime.timedelta(hours=6))
    now = datetime.datetime.now(bd_tz)
    upd_str = now.strftime('%d-%b-%Y %I:%M %p')
    
    if is_national:
        # National / Head Office master view: contains all data & division switch tabs
        page_rows = rows
        emp_used = {u: emp_map[u] for u in emp_map if u in {r['u'] for r in rows}}
        data_payload = {
            'rows': page_rows,
            'national': True,
            'demo': False,
            'scope': '',
            'emp': emp_used,
            'upd': upd_str
        }
        nav_links = [
            ('All (National)', '', '🌐 All (National)'),
            ('Div-1', 'Div-1', '🏢 Div-1'),
            ('Div-2', 'Div-2', '🏢 Div-2'),
            ('Div-3', 'Div-3', '🏢 Div-3'),
            ('Rig-1', 'Rig-1', '🏢 Rig-1')
        ]
        nav_buttons = ''.join(
            f'<button class="scope-tab" data-scope="{s_val}" onclick="switchDivision(\'{s_val}\')" style="border:1px solid rgba(255,255,255,0.25);border-radius:8px;padding:6px 14px;margin-right:6px;font-size:13px;font-weight:{"700" if s_val == "" else "500"};background:{"#fff" if s_val == "" else "rgba(255,255,255,0.12)"};color:{"var(--b1)" if s_val == "" else "#e2e8f0"};cursor:pointer;transition:all 0.2s ease;">{label}</button>'
            for name, s_val, label in nav_links
        )
        nav_html = f'''<div class="nav-bar">
    <span style="opacity:0.8;">Dashboards:</span>
    {nav_buttons}
  </div>'''
    else:
        # STRICT ISOLATION: Embed ONLY this division's data. Zero visibility of other divisions!
        page_rows = [r for r in rows if r['d'] == scope]
        emp_used = {u: emp_map[u] for u in emp_map if u in {r['u'] for r in page_rows}}
        data_payload = {
            'rows': page_rows,
            'national': False,
            'demo': False,
            'scope': scope,
            'emp': emp_used,
            'upd': upd_str
        }
        nav_html = f'''<div style="margin-top:10px;display:flex;align-items:center;gap:8px;">
    <span style="background:rgba(255,255,255,0.2);border:1px solid rgba(255,255,255,0.45);border-radius:8px;padding:5px 14px;font-size:13px;font-weight:700;color:#ffffff;display:inline-flex;align-items:center;gap:6px;">🏢 {scope} Exclusive Dashboard</span>
    <span style="opacity:0.85;font-size:12px;color:#f1f5f9;">(Locked to {scope} data only)</span>
  </div>'''
    html = f"""<!DOCTYPE html>
<html lang="en"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1, viewport-fit=cover">
<title>{title}</title>
<script src="https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js"></script>
<style>
:root{{--bg:#f3f6fb;--card:#fff;--ink:#14213d;--mut:#6b7a90;--line:#e3e9f2;--pos:#0f9d58;--neg:#d93025;--posbg:#e3f6ec;--negbg:#fde8e6;--b1:#1f3a93;--b2:#6d28d9;--acc:#f59e0b;box-sizing:border-box;padding-top:env(safe-area-inset-top,0px);padding-bottom:env(safe-area-inset-bottom,0px)}}
@media (prefers-color-scheme:dark){{:root:not([data-theme="light"]){{--bg:#0e1525;--card:#18213a;--ink:#e8edf7;--mut:#9aa8c2;--line:#2a3555;--posbg:#083820;--negbg:#3f1414;--b1:#3b82f6;--b2:#8b5cf6}}}}
:root[data-theme="dark"]{{--bg:#0e1525;--card:#18213a;--ink:#e8edf7;--mut:#9aa8c2;--line:#2a3555;--posbg:#083820;--negbg:#3f1414;--b1:#3b82f6;--b2:#8b5cf6}}
html{{scroll-padding-top:env(safe-area-inset-top,0px)}}
*{{box-sizing:border-box}}body{{margin:0;background:var(--bg);color:var(--ink);font:14px/1.45 system-ui,-apple-system,Segoe UI,Roboto,sans-serif}}
header{{background:linear-gradient(120deg,var(--b1),var(--b2));color:#fff;padding:16px 20px}}
header h1{{margin:0;font-size:20px;display:flex;align-items:center;justify-content:space-between;flex-wrap:wrap;gap:10px}}
header p{{margin:6px 0 0;opacity:.9;font-size:12px}}
.nav-bar{{margin-top:10px;padding:6px 0;border-top:1px solid rgba(255,255,255,0.2);display:flex;flex-wrap:wrap;gap:8px;font-size:13px;align-items:center}}
.adm-bar{{margin-top:10px;display:flex;flex-wrap:wrap;gap:10px;align-items:center;background:rgba(0,0,0,0.15);padding:8px 12px;border-radius:8px}}
.demo{{background:var(--acc);color:#222;text-align:center;padding:6px;font-weight:600;font-size:12px}}
main{{padding:14px 16px;max-width:1400px;margin:auto}}
.bar{{display:flex;flex-wrap:wrap;gap:8px;background:var(--card);border:1px solid var(--line);border-radius:12px;padding:10px;margin-bottom:12px;align-items:flex-end}}
.bar label{{font-size:11px;color:var(--mut);display:flex;flex-direction:column;gap:2px;min-width:120px}}
.bar select,.bar input{{padding:7px 8px;border:1px solid var(--line);border-radius:8px;background:var(--card);color:var(--ink);font-size:13px}}
.bar button{{padding:8px 14px;border:0;border-radius:8px;background:var(--b1);color:#fff;font-weight:600;cursor:pointer}}
.cards{{display:grid;grid-template-columns:repeat(auto-fit,minmax(150px,1fr));gap:10px;margin-bottom:12px}}
.card{{background:var(--card);border:1px solid var(--line);border-radius:12px;padding:12px;border-top:3px solid var(--b1);box-shadow:0 1px 3px rgba(0,0,0,0.06)}}
.card small{{color:#334155;display:block;font-size:12px;font-weight:700;margin-bottom:2px}}
.card b{{font-size:22px;font-weight:800;color:#0f172a}}
.card.pos{{border-top-color:#10b981}}
.card.neg{{border-top-color:#ef4444}}
.card.big{{background:linear-gradient(135deg,var(--b1),var(--b2));color:#ffffff !important}}
.card.big.pos{{background:linear-gradient(135deg,#047857,#10b981) !important;color:#ffffff !important;border:1px solid #059669 !important;box-shadow:0 4px 14px rgba(16,185,129,0.35)}}
.card.big.neg{{background:linear-gradient(135deg,#b91c1c,#ef4444) !important;color:#ffffff !important;border:1px solid #dc2626 !important;box-shadow:0 4px 14px rgba(239,68,68,0.35)}}
.card.big, .card.big *{{color:#ffffff !important}}
.pos-t{{color:#059669 !important;font-weight:700}}.neg-t{{color:#dc2626 !important;font-weight:700}}
section{{background:var(--card);border:1px solid var(--line);border-radius:12px;padding:12px;margin-bottom:12px}}
h2{{margin:0 0 8px;font-size:14px}}.grid{{display:grid;grid-template-columns:repeat(auto-fit,minmax(340px,1fr));gap:10px;margin-bottom:12px}}
.sc{{overflow-x:auto;max-width:100%}}table{{border-collapse:collapse;width:100%;font-size:12px}}
th{{background:var(--b1);color:#fff;padding:6px 8px;text-align:right;white-space:nowrap;position:sticky;top:0}}
th:first-child{{text-align:left}}
td{{padding:5px 8px;border-bottom:1px solid var(--line);text-align:right;white-space:nowrap}}
td:first-child{{text-align:left}}
tr.k{{cursor:pointer}}tr.k:hover td{{background:var(--bg)}}tr.l td{{background:var(--negbg)}}
.chip{{padding:2px 8px;border-radius:10px;font-weight:600;font-size:11px}}.chip.ok{{background:var(--posbg);color:var(--pos)}}.chip.err{{background:var(--negbg);color:var(--neg)}}
.br{{display:grid;grid-template-columns:140px 1fr 90px;gap:6px;align-items:center;margin:4px 0;font-size:12px}}.br i{{display:block;height:14px;border-radius:4px}}
.mut{{color:var(--mut)}}
.up{{padding:8px 14px;border:0;border-radius:8px;background:#fff;color:var(--b1);font-weight:700;cursor:pointer;display:inline-flex;align-items:center;gap:6px;font-size:13px;box-shadow:0 2px 4px rgba(0,0,0,0.1)}}
.up:hover{{background:#f0f4ff}}
.exp-btn{{padding:8px 12px;border:1px solid rgba(255,255,255,0.4);border-radius:8px;background:rgba(255,255,255,0.15);color:#fff;font-weight:600;cursor:pointer;font-size:12px}}
.exp-btn:hover{{background:rgba(255,255,255,0.25)}}
#msg{{font-size:12px;font-weight:600;color:#fef08a;margin-left:8px}}
</style></head><body>
<header>
  <h1>
    <span id="pageTitle">{title}</span>
  </h1>
  <p>Package &amp; Price – Profit / Loss monitoring · Amounts in BDT · Last updated: <span id="upd">{upd_str}</span> <span style="display:inline-flex;align-items:center;gap:5px;background:rgba(16,185,129,0.18);border:1px solid #10b981;color:#10b981;font-weight:700;font-size:11px;padding:2px 8px;border-radius:12px;margin-left:8px"><span style="width:7px;height:7px;background:#10b981;border-radius:50%;box-shadow:0 0 6px #10b981;display:inline-block"></span> LIVE AUTO-SYNC ACTIVE</span></p>
  
  {nav_html}

  <div class="adm-bar" id="adm">
    <button class="sync-now-btn" id="syncBtn" style="background:#10b981;color:#fff;font-weight:700;padding:8px 16px;border-radius:8px;border:none;cursor:pointer;display:inline-flex;align-items:center;gap:6px;font-size:13px;box-shadow:0 2px 6px rgba(16,185,129,0.35);">
      <span id="syncIcon" style="display:inline-block;transition:transform 0.5s ease;">🔄</span> <span id="syncText">Sync / Refresh Now</span>
    </button>
    <button class="up" id="upb" style="padding:8px 14px;border:0;border-radius:8px;background:#fff;color:var(--b1);font-weight:700;cursor:pointer;display:inline-flex;align-items:center;gap:6px;font-size:13px;">📁 Load Excel File</button>
    <input type="file" id="upf" accept=".xlsx,.xls" hidden>
    <button class="exp-btn" id="expBtn">💾 Save/Export HTML</button>
    <button class="exp-btn" id="resetBtn" style="opacity:0.8;">↺ Reset</button>
    <span style="display:inline-flex;align-items:center;gap:6px;background:rgba(255,255,255,0.12);padding:4px 10px;border-radius:6px;font-size:12px;color:#e2e8f0;margin-left:auto;">
      <span style="width:7px;height:7px;background:#10b981;border-radius:50%;box-shadow:0 0 6px #10b981;display:inline-block"></span>
      <span id="syncStatus">Auto-sync active (every 15s)</span>
    </span>
    <span id="msg"></span>
  </div>
</header>

<div class="demo" id="demo" hidden>SAMPLE DATA – for design preview only.</div>

<main>
  <div class="bar" id="bar"></div>
  <div class="cards" id="cards"></div>
  <div class="grid">
    <section><h2>Net profit / (loss) by Area</h2><div id="b_a"></div></section>
    <section><h2>Net profit / (loss) by Package</h2><div id="b_pk"></div></section>
  </div>
  <div id="tabs"></div>
  <section>
    <h2>Vehicle-wise / customer-wise profit &amp; loss <span class="mut" id="vn"></span></h2>
    <div class="sc" style="max-height:500px">
      <table id="vt"></table>
    </div>
    <button id="more" style="margin-top:8px;padding:6px 12px;border:1px solid var(--line);border-radius:8px;background:var(--card);cursor:pointer;display:none;">Load more rows…</button>
  </section>
</main>

<script id="data" type="application/json">{json.dumps(data_payload, ensure_ascii=False)}</script>

<script>
const $ = s => document.getElementById(s);
let D = JSON.parse(document.getElementById('data').textContent);

const storageKey = 'pnl_data_v5_' + (D.scope || 'National');
try {{
  const cached = localStorage.getItem(storageKey);
  if (cached) {{
    const parsed = JSON.parse(cached);
    if (parsed && parsed.rows && parsed.rows.length) {{
      D = parsed;
      const updEl = $('upd');
      if (updEl) updEl.textContent = (D.upd || '') + ' (from browser memory)';
    }}
  }}
}} catch(e) {{}}

let E = D.emp || {{}};
let R = D.rows;
const F = {{d: '', m: '', a: '', u: '', pk: '', sg: '', q: ''}};
let lim = 100, sortAsc = true;
const lab = (k, v) => k === 'u' && E[v] ? v + ' · ' + E[v] : v;

// Initial scope selection from hash or default configuration
const initHash = (window.location.hash || '').replace('#', '').trim();
if (['Div-1', 'Div-2', 'Div-3', 'Rig-1'].includes(initHash)) {{
  F.d = initHash;
}} else if (D.scope && ['Div-1', 'Div-2', 'Div-3', 'Rig-1'].includes(D.scope)) {{
  F.d = D.scope;
}}

// In-Page Interactive Division Switcher (Works seamlessly on OneDrive shared links!)
function switchDivision(divName) {{
  F.d = divName;
  F.a = '';
  F.u = '';
  lim = 100;
  
  // Update Tab buttons visual state
  document.querySelectorAll('.scope-tab').forEach(b => {{
    const isAct = (b.dataset.scope || '') === (divName || '');
    b.style.background = isAct ? '#fff' : 'rgba(255,255,255,0.12)';
    b.style.color = isAct ? 'var(--b1)' : '#e2e8f0';
    b.style.fontWeight = isAct ? '700' : '500';
    b.style.boxShadow = isAct ? '0 2px 8px rgba(0,0,0,0.2)' : 'none';
  }});

  // Update Header Title
  const titleEl = $('pageTitle');
  const newTitle = divName ? (divName + ' – Package & Price P&L Dashboard') : 'National - Package & Price P&L Dashboard';
  if (titleEl) titleEl.textContent = newTitle;
  document.title = newTitle;

  // Update URL Hash without page jump
  if (window.history && window.history.replaceState) {{
    window.history.replaceState(null, null, divName ? '#' + divName : '#National');
  }}

  go(true);
}}

window.addEventListener('hashchange', () => {{
  const h = (window.location.hash || '').replace('#', '').trim();
  const targetScope = ['Div-1', 'Div-2', 'Div-3', 'Rig-1'].includes(h) ? h : '';
  if (F.d !== targetScope) switchDivision(targetScope);
}});

const fm = n => {{
  const a = Math.abs(n), s = n < 0 ? '-' : '';
  return a >= 1e7 ? s + (a / 1e7).toFixed(2) + ' Cr' : a >= 1e5 ? s + (a / 1e5).toFixed(2) + ' L' : s + Math.round(a).toLocaleString('en-IN');
}};
const full = n => Math.round(n).toLocaleString('en-IN');
const cl = n => n < 0 ? 'neg-t' : n > 0 ? 'pos-t' : '';
const uniq = (k, rows) => [...new Set(rows.map(r => r[k]))].filter(Boolean).sort();

function filt() {{
  const q = F.q.toLowerCase();
  return R.filter(r => 
    (!F.d || r.d === F.d) &&
    (!F.m || r.m === F.m) &&
    (!F.a || r.a === F.a) &&
    (!F.u || r.u === F.u) &&
    (!F.pk || r.pk === F.pk) &&
    (!F.sg || r.sg === F.sg) &&
    (!q || [r.a, r.u, r.c, r.ch, r.md, r.d, r.pk, r.sg, r.tn || '', E[r.u] || ''].some(v => String(v).toLowerCase().includes(q)))
  );
}}

function sel(id, label, k, opts) {{
  return `<label>${{label}}<select data-f="${{k}}"><option value="">All</option>${{opts.map(o => `<option value="${{o}}"${{F[k] === o ? ' selected' : ''}}>${{lab(k, o)}}</option>`).join('')}}</select></label>`;
}}

function bar() {{
  let h = '';
  if (D.national) h += sel(0, 'Division', 'd', uniq('d', R));
  h += sel(0, 'Month', 'm', uniq('m', R)) +
       sel(0, 'Area', 'a', uniq('a', R.filter(r => !F.d || r.d === F.d))) +
       sel(0, 'Sales Unit', 'u', uniq('u', R.filter(r => (!F.d || r.d === F.d) && (!F.a || r.a === F.a)))) +
       sel(0, 'Package', 'pk', uniq('pk', R)) +
       sel(0, 'Segment', 'sg', uniq('sg', R));
  h += `<label style="flex:1;min-width:200px">Search (area, unit, sales person, customer, chassis, model, tenure)<input id="q" value="${{F.q.replace(/"/g, '')}}" placeholder="Type to filter…"></label>`;
  h += `<button id="rs">Reset filters</button>`;
  $('bar').innerHTML = h;

  $('bar').querySelectorAll('select').forEach(e => e.onchange = () => {{
    F[e.dataset.f] = e.value;
    if (e.dataset.f === 'd') {{ F.a = ''; F.u = ''; }}
    if (e.dataset.f === 'a') {{ F.u = ''; }}
    lim = 100;
    go(true);
  }});
  $('q').oninput = e => {{ F.q = e.target.value; lim = 100; go(false); }};
  $('rs').onclick = () => {{ Object.keys(F).forEach(k => F[k] = ''); lim = 100; go(true); }};
}}

const S = a => ({{
  n: a.reduce((s, r) => s + r.q, 0),
  cl: a.reduce((s, r) => s + r.cl, 0),
  rg: a.reduce((s, r) => s + (r.rg || 0), 0),
  pv: a.reduce((s, r) => s + r.pv, 0),
  vc: a.reduce((s, r) => s + r.vc, 0),
  dc: a.reduce((s, r) => s + (r.dc || 0), 0),
  ac: a.reduce((s, r) => s + (r.ac || 0), 0),
  net: a.reduce((s, r) => s + r.net, 0)
}});

function grp(rows, k) {{
  const m = {{}};
  rows.forEach(r => (m[r[k]] = m[r[k]] || []).push(r));
  return Object.entries(m).map(([key, a]) => ({{ key, ...S(a), net_u: a.length ? S(a).net / a.reduce((s, r) => s + r.q, 0) : 0 }})).sort((x, y) => y.net - x.net);
}}

function cards(s) {{
  const isProf = s.net >= 0;
  const c = (l, v, x = '') => `<div class="card ${{x}}"><small style="color:#334155;font-size:12px;font-weight:700;">${{l}}</small><b class="${{x === 'pos' ? 'pos-t' : x === 'neg' ? 'neg-t' : cl(v)}}" style="font-size:22px;font-weight:800;">${{fm(v)}}</b></div>`;
  $('cards').innerHTML = `
    <div class="card big ${{isProf ? 'pos' : 'neg'}}">
      <div style="display:flex;justify-content:space-between;align-items:center;margin-bottom:6px">
        <span style="font-weight:800;font-size:13px;letter-spacing:0.5px;color:#ffffff !important;display:inline-flex;align-items:center;gap:6px;text-shadow:0 1px 2px rgba(0,0,0,0.3);"><span style="display:inline-block;width:9px;height:9px;border-radius:50%;background:#ffffff;box-shadow:0 0 6px #ffffff;margin-right:2px;"></span> NET ${{isProf ? 'PROFIT' : 'LOSS'}}</span>
        <span style="background:rgba(255,255,255,0.3);color:#ffffff !important;font-size:11px;font-weight:800;padding:3px 10px;border-radius:12px;letter-spacing:0.5px;text-transform:uppercase;border:1px solid rgba(255,255,255,0.6);text-shadow:0 1px 2px rgba(0,0,0,0.25);">${{isProf ? 'PROFIT' : 'LOSS'}}</span>
      </div>
      <b style="font-size:28px;display:block;margin:4px 0;color:#ffffff !important;font-weight:800;text-shadow:0 1px 3px rgba(0,0,0,0.3);letter-spacing:0.3px;">${{fm(s.net)}}</b>
      <span style="color:#ffffff !important;font-weight:700;font-size:12px;display:block;letter-spacing:0.2px;text-shadow:0 1px 2px rgba(0,0,0,0.25);">${{full(s.net)}} BDT &bull; ${{isProf ? 'Overall Profit' : 'Overall Loss'}}</span>
    </div>
    <div class="card">
      <small style="color:#334155;font-size:12px;font-weight:700;">Total Vehicles</small>
      <b style="font-size:24px;color:#0f172a;font-weight:800;">${{s.n}}</b>
      <small style="color:${{isProf ? '#059669' : '#dc2626'}};font-weight:700;font-size:12px;margin-top:2px;">
        ${{s.n ? (isProf ? '+' : '') + fm(s.net / s.n) + ' ' + (isProf ? 'profit' : 'loss') + ' / unit' : ''}}
      </small>
    </div>
    ${{c('Cash loss', s.cl, 'neg')}}
    ${{s.rg ? c('Regi / Insurance gain', s.rg, 'pos') : ''}}
    ${{c('Price variance', s.pv, s.pv >= 0 ? 'pos' : 'neg')}}
    ${{c('VECV support', s.vc, 'pos')}}
    ${{c('Dealer comm. saved', s.dc, s.dc >= 0 ? 'pos' : 'neg')}}
    ${{s.ac ? c('Agent comm. (deduction)', s.ac, 'neg') : ''}}
  `;
}}

function bars(id, g) {{
  const mx = Math.max(1, ...g.map(x => Math.abs(x.net)));
  $(id).innerHTML = g.length ? g.map(x => `
    <div class="br" title="${{x.key}}: ${{full(x.net)}} BDT (${{x.n}} Qty)">
      <div style="overflow:hidden;text-overflow:ellipsis;white-space:nowrap" title="${{x.key}} (${{x.n}} Qty)">${{x.key}} <span class="mut" style="font-weight:600">(${{x.n}})</span></div>
      <div style="background:var(--line);border-radius:4px;overflow:hidden;height:14px">
        <i style="width:${{(Math.abs(x.net) / mx * 100).toFixed(1)}}%;background:${{x.net < 0 ? 'var(--neg)' : 'var(--pos)'}}"></i>
      </div>
      <div style="text-align:right" class="${{cl(x.net)}}">${{fm(x.net)}}</div>
    </div>`).join('') : '<div class="mut">No data</div>';
}}

function tbl(title, k, g, fk) {{
  return `
  <section>
    <h2>${{title}} <span class="mut">(click a row to filter)</span></h2>
    <div class="sc">
      <table>
        <tr><th>${{title.replace('By ', '')}}</th><th>Qty</th><th>Cash Loss</th><th>Price Var.</th><th>VECV</th><th>Net P&amp;L</th><th>Per Unit</th><th>Status</th></tr>
        ${{g.map(x => `
          <tr class="k ${{x.net < 0 ? 'l' : ''}}" data-k="${{fk}}" data-v="${{x.key}}">
            <td><b>${{lab(fk, x.key)}}</b></td>
            <td>${{x.n}}</td>
            <td class="neg-t">${{fm(x.cl)}}</td>
            <td class="${{cl(x.pv)}}">${{fm(x.pv)}}</td>
            <td class="pos-t">${{fm(x.vc)}}</td>
            <td class="${{cl(x.net)}}"><b>${{fm(x.net)}}</b></td>
            <td class="${{cl(x.net_u)}}">${{fm(x.net_u)}}</td>
            <td><span class="chip ${{x.net >= 0 ? 'ok' : 'err'}}">${{x.net >= 0 ? 'PROFIT' : 'LOSS'}}</span></td>
          </tr>`).join('')}}
      </table>
    </div>
  </section>`;
}}

function veh(a) {{
  const s = [...a].sort((x, y) => sortAsc ? x.net - y.net : y.net - x.net);
  $('vn').textContent = `· ${{a.length}} rows, worst first`;
  $('vt').innerHTML = `
    <tr>
      <th>Month</th><th>Customer</th><th>Chassis</th><th>Division</th><th>Area</th><th>Unit</th><th>Sales Person</th><th>Model</th><th>Package</th><th>Tenure</th><th>Qty</th><th>Declared Price</th><th>Actual Price</th><th>Price Var</th><th>Declared DP</th><th>Actual DP</th><th>DP Var</th><th>Cash Loss</th><th>VECV</th><th>Regi Gain</th><th>Dealer Comm Saved</th><th>Agent Comm</th><th id="nh" style="cursor:pointer" title="Click to reverse sort">Net P&amp;L ⬍</th><th>Status</th>
    </tr>
    ${{s.slice(0, lim).map(r => `
      <tr class="${{r.net < 0 ? 'l' : ''}}">
        <td>${{r.m}}</td>
        <td style="text-align:left;max-width:180px;overflow:hidden;text-overflow:ellipsis" title="${{r.c}}"><b>${{r.c}}</b></td>
        <td style="font-family:monospace">${{r.ch}}</td>
        <td>${{r.d}}</td>
        <td>${{r.a}}</td>
        <td>${{r.u}}</td>
        <td style="text-align:left">${{E[r.u] || ''}}</td>
        <td style="text-align:left"><b>${{r.md}}</b></td>
        <td>${{r.pk}}</td>
        <td>${{r.tn || '-'}}</td>
        <td>${{r.q}}</td>
        <td>${{full(r.dp)}}</td>
        <td>${{full(r.ap)}}</td>
        <td class="${{cl(r.pv)}}">${{r.pk === 'Cash' ? '-' : full(r.pv)}}</td>
        <td>${{r.pk === 'Cash' ? '-' : full(r.ddp)}}</td>
        <td>${{r.pk === 'Cash' ? '-' : full(r.adp)}}</td>
        <td class="${{r.pk === 'Cash' ? '' : cl(r.adp - r.ddp)}}">${{r.pk === 'Cash' ? '-' : full(r.adp - r.ddp)}}</td>
        <td class="neg-t">${{full(r.cl)}}</td>
        <td class="pos-t">${{full(r.vc)}}</td>
        <td class="pos-t">${{r.rg ? full(r.rg) : '-'}}</td>
        <td class="${{cl(r.dc)}}">${{r.dc ? full(r.dc) : '-'}}</td>
        <td class="${{cl(r.ac)}}">${{r.ac ? full(r.ac) : '-'}}</td>
        <td class="${{cl(r.net)}}"><b>${{full(r.net)}}</b></td>
        <td><span class="chip ${{r.net >= 0 ? 'ok' : 'err'}}">${{r.net >= 0 ? 'PROFIT' : 'LOSS'}}</span></td>
      </tr>`).join('')}}
  `;
  $('nh').onclick = () => {{ sortAsc = !sortAsc; go(false); }};
  $('more').style.display = a.length > lim ? '' : 'none';
}}

function go(rebuildBar) {{
  if (rebuildBar) bar();
  const a = filt();
  cards(S(a));
  const ga = grp(a, 'a');
  bars('b_a', ga);
  bars('b_pk', grp(a, 'pk'));

  $('tabs').innerHTML = 
    (D.national ? tbl('By Division', 'd', grp(a, 'd'), 'd') : '') +
    tbl('By Area', 'a', ga, 'a') +
    tbl('By Sales Unit', 'u', grp(a, 'u'), 'u') +
    tbl('By Package', 'pk', grp(a, 'pk'), 'pk') +
    tbl('By Segment', 'sg', grp(a, 'sg'), 'sg') +
    tbl('By Model', 'md', grp(a, 'md'), 'md');

  veh(a);

  $('tabs').querySelectorAll('tr.k').forEach(t => t.onclick = () => {{
    const k = t.dataset.k;
    if (k === 'md') {{ F.q = t.dataset.v; }} else {{ F[k] = t.dataset.v; }}
    lim = 100;
    go(true);
  }});
}}

$('more').onclick = () => {{ lim += 200; go(false); }};
if (D.demo) $('demo').hidden = false;
switchDivision(F.d);

// ----------------- Client-side Excel Upload & Sync -----------------
const msg = h => {{ $('msg').innerHTML = h; }};

function parseClientWorkbook(wb, scope) {{
  const S = n => {{
    const s = wb.Sheets[n];
    if (!s) throw new Error('Sheet "' + n + '" not found in uploaded file.');
    return s;
  }};
  const pm = S('Price Master'), as_sheet = S('Assumptions'), au = S('Area & Units');
  const v = (s, a) => {{ const c = s[a]; return c ? c.v : undefined; }};

  const VE = Number(v(as_sheet, 'C6')) || 0;
  const DE = Number(v(as_sheet, 'C7')) || 0;

  const PKN = [], PKG = [];
  for (let r = 24; r <= 35; r++) {{
    const pn = v(as_sheet, 'A' + r);
    if (pn) {{
      PKN.push(String(pn).trim());
      PKG.push(String(v(as_sheet, 'B' + r) || '').trim());
    }}
  }}

  // Check headers in Price Master Row 5
  let colCash = 'G', colCashEmi = 'Q', col5_29 = 'M', col5_24 = 'N', col8_29 = 'O', col13_60 = 'P', col7_35 = 'AE';
  for (let c = 1; c <= 35; c++) {{
    const cl = XLSX.utils.encode_col(c - 1);
    const h = String(v(pm, cl + '5') || '').toLowerCase().trim();
    if (h.includes('proposed cash')) colCash = cl;
    else if (h.includes('cash emi') && h.includes('price')) colCashEmi = cl;
    else if (h.includes('7%') || h.includes('35')) col7_35 = cl;
    else if (h.includes('price') && !h.includes('profit') && !h.includes('instl') && !h.includes('check')) {{
      if (h.includes('5%') && h.includes('24')) col5_24 = cl;
      else if (h.includes('5%') && h.includes('29')) col5_29 = cl;
      else if (h.includes('8%')) col8_29 = cl;
      else if (h.includes('13.75%') || h.includes('60')) col13_60 = cl;
    }}
  }}

  const P = {{}};
  for (let r = 6; r <= 28; r++) {{
    const m = v(pm, 'C' + r);
    if (m) {{
      const pres_cash = Number(v(pm, 'E' + r)) || 0;
      const prop_retail = Number(v(pm, 'F' + r)) || 0;
      const prop_cash = Number(v(pm, 'G' + r)) || 0;
      const dp_credit = Number(v(pm, 'J' + r)) || 0;
      let dp_cashemi = Number(v(pm, 'K' + r)) || 0;
      if (!dp_cashemi && pres_cash) dp_cashemi = pres_cash * 0.40;

      const pmap = {{}};
      PKN.forEach(pkg => {{
        let tc = colCash;
        if (pkg.includes('Cash EMI')) tc = colCashEmi;
        else if (pkg === 'Cash') tc = colCash;
        else if (pkg.includes('5%') && pkg.includes('24')) tc = col5_24;
        else if (pkg.includes('5%')) tc = col5_29;
        else if (pkg.includes('8%')) tc = col8_29;
        else if (pkg.includes('7%') || pkg.includes('35')) tc = col7_35;
        else if (pkg.includes('13.75%') || pkg.includes('60')) tc = col13_60;

        let val = tc ? (Number(v(pm, tc + r)) || 0) : 0;
        if (!val) {{
          const pl = pkg.toLowerCase();
          if (pl === 'cash') val = prop_cash;
          else if (pl.includes('cash emi')) val = (pres_cash - dp_cashemi) * 0.1375 + pres_cash;
          else if (pl.includes('5%') && pl.includes('24')) val = Math.round((((prop_retail - dp_credit) * 0.05 / 12 * 24) + prop_retail) / 1000) * 1000;
          else if (pl.includes('5%')) val = Math.round((((prop_retail - dp_credit) * 0.05 / 12 * 29) + prop_retail) / 1000) * 1000;
          else if (pl.includes('8%')) val = Math.round((((prop_retail - dp_credit) * 0.08 / 12 * 29) + prop_retail) / 1000) * 1000;
          else if (pl.includes('9%') || pl.includes('36')) val = Math.round((((prop_retail - dp_credit) * 0.09 / 12 * 36) + prop_retail) / 1000) * 1000;
          else if (pl.includes('7%') || pl.includes('35')) val = Math.round((((prop_retail - dp_credit) * 0.07 / 12 * 35) + prop_retail) / 1000) * 1000;
          else if (pl.includes('13.75%') || pl.includes('60')) val = ((prop_retail - dp_credit) * 0.1375 / 12 * 60) + prop_retail;
        }}
        pmap[pkg] = val;
      }});

      P[String(m).trim()] = {{
        sg: String(v(pm, 'A' + r) || '').trim(),
        pres_cash,
        cd: Number(v(pm, 'I' + r)) || 0,
        rg: Number(v(pm, 'AC' + r)) || 0,
        pmap,
        dce: dp_cashemi,
        dcc: dp_credit
      }};
    }}
  }}

  const em = {{}};
  for (let r = 5; r <= 400; r++) {{
    const u = v(au, 'C' + r);
    if (u) em[String(u).trim()] = String(v(au, 'E' + r) || '').trim();
  }}

  const MN = ['Jan','Feb','Mar','Apr','May','Jun','Jul','Aug','Sep','Oct','Nov','Dec'];
  const rows = [];

  wb.SheetNames.forEach(n => {{
    if (!n.endsWith(' Data')) return;
    const dv = n.slice(0, -5).trim();
    if (scope && dv !== scope) return;
    const ws = wb.Sheets[n];

    const h7 = String(v(ws, 'G4') || '').toLowerCase();
    const isClean = h7.includes('actual');
    const apCol = isClean ? 'G' : 'I';
    const adpCol = isClean ? 'H' : 'J';
    const tnCol = isClean ? 'I' : 'K';
    const dcCol = isClean ? 'J' : 'L';
    const acCol = isClean ? 'K' : 'M';
    const rgCol = isClean ? 'L' : 'N';
    const areaCol = isClean ? 'Z' : 'AE';
    const unitCol = isClean ? 'AA' : 'AF';

    for (let r = 6; r <= 1005; r++) {{
      const md_raw = v(ws, 'D' + r), pk_raw = v(ws, 'E' + r);
      if (!md_raw || !pk_raw) continue;
      const md = String(md_raw).trim(), pk = String(pk_raw).trim();
      const q = Number(v(ws, 'F' + r));
      const pi = PKN.findIndex(p => p.toLowerCase() === pk.toLowerCase());
      if (!P[md] || pi < 0 || !q) continue;

      let dt = v(ws, 'A' + r);
      dt = dt instanceof Date ? new Date(dt.getTime() + 43200000) : typeof dt === 'number' ? new Date(Math.round((dt - 25569) * 864e5)) : null;

      const m = P[md], g = PKG[pi];
      const ap = Number(v(ws, apCol + r)) || 0;
      const adp = g === 'Cash' ? 0 : (Number(v(ws, adpCol + r)) || 0);
      const dp = m.pmap[pk] || 0;
      const ddp = g === 'Cash' ? 0 : g === 'Cash EMI' ? m.dce : m.dcc;

      const tn = String(v(ws, tnCol + r) || '').trim();
      const dc_amt = Number(v(ws, dcCol + r)) || 0;
      const ac_amt = Number(v(ws, acCol + r)) || 0;
      const rg_amt = Number(v(ws, rgCol + r)) || 0;

      const pres_cash = m.pres_cash || 0;
      let cl = 0, vc = 0, pv = 0;
      if (g === 'Cash') {{
        const cash_loss_val = (pres_cash && ap && ap < pres_cash) ? (pres_cash - ap) : 0;
        cl = -q * cash_loss_val;
        vc = q * cash_loss_val;
        pv = 0; // Price variance strictly for installment (kisti) only
      }} else {{
        cl = 0;
        vc = 0;
        pv = ap && dp ? q * (ap - dp) : 0;
      }}
      const rg = rg_amt > 0 ? q * rg_amt : 0;
      const dc_cost = dc_amt > 0 ? -q * dc_amt : 0;
      const ac_cost = ac_amt > 0 ? -q * ac_amt : 0;
      const dc_saved = q * (DE - dc_amt);
      const net = cl + rg + pv + vc + dc_saved + ac_cost;

      rows.push({{
        d: dv,
        a: String(v(ws, areaCol + r) || '(no area)').trim(),
        u: String(v(ws, unitCol + r) || '(no unit)').trim(),
        m: dt ? MN[dt.getUTCMonth()] + '-' + String(dt.getUTCFullYear()).slice(2) : 'n/a',
        c: String(v(ws, 'C' + r) || '').trim(),
        ch: String(v(ws, 'B' + r) || '').trim(),
        md, pk, tn, sg: m.sg, q, dp, ap, ddp, adp, cl, rg, pv, vc, dc: dc_saved, dc_cost, ac: ac_cost,
        net
      }});
    }}
  }});

  const emp = {{}};
  rows.forEach(r => {{ if (em[r.u]) emp[r.u] = em[r.u]; }});
  const now = new Date();
  const upd = String(now.getDate()).padStart(2, '0') + '-' + MN[now.getMonth()] + '-' + now.getFullYear() + ' ' + now.toLocaleTimeString();

  return {{ rows, national: D.national, demo: false, scope: D.scope || '', emp, upd }};
}}

$('upb').onclick = () => $('upf').click();

$('upf').onchange = async e => {{
  const f = e.target.files[0];
  e.target.value = '';
  if (!f) return;
  msg('⏳ Reading Excel file...');
  try {{
    const buffer = await f.arrayBuffer();
    let wb;
    try {{
      wb = XLSX.read(buffer, {{ type: 'array', cellDates: true, password: '{EXCEL_PASSWORD}' }});
    }} catch(pe) {{
      wb = XLSX.read(buffer, {{ type: 'array', cellDates: true }});
    }}
    const pend = parseClientWorkbook(wb, D.scope || '');
    if (!pend.rows.length) {{
      msg('⚠️ No valid vehicle data found in uploaded Excel file.');
      return;
    }}
    D = pend;
    R = D.rows;
    E = D.emp || {{}};
    $('upd').textContent = D.upd + ' (uploaded)';
    $('demo').hidden = true;
    go(true);

    try {{
      localStorage.setItem(storageKey, JSON.stringify(pend));
    }} catch(e) {{}}

    msg(`✅ Loaded ${{pend.rows.length}} vehicles successfully!`);
    setTimeout(() => msg(''), 6000);
  }} catch(err) {{
    console.error(err);
    msg('❌ Error: ' + err.message);
  }}
}};

$('resetBtn').onclick = () => {{
  try {{
    localStorage.removeItem(storageKey);
  }} catch(e) {{}}
  window.location.reload();
}};

$('expBtn').onclick = () => {{
  const clone = document.documentElement.cloneNode(true);
  clone.querySelector('#data').textContent = JSON.stringify(D);
  ['bar', 'cards', 'b_a', 'b_pk', 'tabs', 'vt', 'vn', 'msg'].forEach(id => {{
    const el = clone.querySelector('#' + id);
    if (el) el.innerHTML = '';
  }});
  const blob = new Blob(['<!DOCTYPE html>\\n' + clone.outerHTML], {{ type: 'text/html;charset=utf-8' }});
  const a = document.createElement('a');
  a.href = URL.createObjectURL(blob);
  a.download = document.title + '.html';
  a.click();
}};
// Live Auto-Sync & Manual Refresh System
let lastDataUpd = D.upd || '';
let lastXlMeta = '';
let isChecking = false;
let rotAngle = 0;

async function checkLiveUpdates(isManual = false) {{
  if (isChecking) return;
  isChecking = true;
  
  const syncIcon = $('syncIcon');
  const syncText = $('syncText');
  const syncStatus = $('syncStatus');
  
  if (syncIcon) {{
    rotAngle += 360;
    syncIcon.style.transform = 'rotate(' + rotAngle + 'deg)';
  }}
  if (isManual && syncText) syncText.textContent = 'Checking...';
  if (syncStatus) syncStatus.textContent = 'Checking updates...';
  
  let updated = false;

  try {{
    const isLocalServer = ['localhost', '127.0.0.1'].includes(window.location.hostname);

    // 1. Try direct Excel fetch ONLY on local HTTP server when workbook modified metadata changes
    if (isLocalServer) {{
      try {{
        const ctrl = new AbortController();
        const tid = setTimeout(() => ctrl.abort(), 8000);
        const headRes = await fetch('HeadOffice_Master_PnL.xlsx?_t=' + Date.now(), {{ method: 'HEAD', cache: 'no-store', signal: ctrl.signal }});
        clearTimeout(tid);
        if (headRes.ok) {{
          const meta = (headRes.headers.get('Last-Modified') || '') + '|' + (headRes.headers.get('Content-Length') || '');
          if (meta && meta !== lastXlMeta && lastXlMeta !== '') {{
            const xlRes = await fetch('HeadOffice_Master_PnL.xlsx?_t=' + Date.now(), {{ cache: 'no-store' }});
            if (xlRes.ok && typeof XLSX !== 'undefined') {{
              const buf = await xlRes.arrayBuffer();
              const wb = XLSX.read(buf, {{ type: 'array' }});
              const fresh = parseClientWorkbook(wb, D.scope || 'National');
              if (fresh && fresh.rows && fresh.rows.length) {{
                lastXlMeta = meta;
                D = fresh;
                R = D.rows;
                E = D.emp || {{}};
                lastDataUpd = D.upd || new Date().toISOString();
                $('upd').textContent = D.upd + ' (Direct Excel Sync)';
                go(false);
                showToast('⚡ Live Update: Dashboard synced directly from HeadOffice_Master_PnL.xlsx!');
                updated = true;
              }}
            }}
          }} else if (meta && lastXlMeta === '') {{
            lastXlMeta = meta;
          }}
        }}
      }} catch (errXl) {{
        // Local Excel fetch unavailable, fall back to HTML sync
      }}
    }}

    // 2. Fetch latest HTML dashboard file from server/cloud (fast, lightweight ~100KB)
    if (!updated && window.location.protocol !== 'file:') {{
      try {{
        const url = window.location.href.split('#')[0].split('?')[0];
        const ctrl = new AbortController();
        const tid = setTimeout(() => ctrl.abort(), 10000);
        const res = await fetch(url + '?_t=' + Date.now(), {{ 
          cache: 'no-store', 
          headers: {{ 'Cache-Control': 'no-cache', 'Pragma': 'no-cache' }},
          signal: ctrl.signal
        }});
        clearTimeout(tid);
        if (res.ok) {{
          const txt = await res.text();
          const match = txt.match(/<script id="data" type="application\\/json">([\\s\\S]*?)<\\/script>/);
          if (match) {{
            const fresh = JSON.parse(match[1]);
            if (fresh && fresh.rows && (fresh.upd !== lastDataUpd || fresh.rows.length !== R.length)) {{
              lastDataUpd = fresh.upd || '';
              D = fresh;
              R = D.rows;
              E = D.emp || {{}};
              $('upd').textContent = D.upd + ' (Auto-synced)';
              go(false);
              showToast('⚡ Live Update: Dashboard updated automatically with latest Excel data!');
              updated = true;
            }}
          }}
        }}
      }} catch (e) {{}}
    }}

    if (isManual) {{
      if (!updated) {{
        showToast('✅ Up to date: You are already viewing the latest data.');
      }}
    }}
  }} finally {{
    if (isManual && syncText) syncText.textContent = 'Sync / Refresh Now';
    if (syncStatus) {{
      const timeStr = new Date().toLocaleTimeString([], {{ hour: '2-digit', minute: '2-digit', second: '2-digit' }});
      syncStatus.textContent = 'Last synced at ' + timeStr + ' (Auto every 15s)';
    }}
    isChecking = false;
  }}
}}

// Hook up manual sync button
const syncBtn = $('syncBtn');
if (syncBtn) {{
  syncBtn.onclick = () => checkLiveUpdates(true);
}}

// Auto-check every 15 seconds
setInterval(() => checkLiveUpdates(false), 15000);

// Auto-check whenever user switches back to this browser tab
window.addEventListener('focus', () => checkLiveUpdates(false));

function showToast(m) {{
  let t = $('live-toast');
  if (!t) {{
    t = document.createElement('div');
    t.id = 'live-toast';
    t.style.cssText = 'position:fixed;bottom:24px;right:24px;background:#065f46;color:#fff;padding:10px 18px;border-radius:12px;font-size:13px;font-weight:700;box-shadow:0 8px 24px rgba(0,0,0,0.25);z-index:99999;transition:all 0.4s ease;display:flex;align-items:center;gap:8px;border:1px solid #10b981;';
    document.body.appendChild(t);
  }}
  t.innerHTML = '<span>🟢</span> ' + m;
  t.style.opacity = '1';
  t.style.transform = 'translateY(0)';
  setTimeout(() => {{
    t.style.opacity = '0';
    t.style.transform = 'translateY(10px)';
  }}, 4500);
}}
</script>
</body></html>"""
    return html

def check_and_fetch_onedrive():
    url = os.environ.get('ONEDRIVE_EXCEL_URL', '').strip()
    if not url:
        return
    print(f"[{datetime.datetime.now().strftime('%H:%M:%S')}] Checking for updates from OneDrive URL...")
    try:
        import urllib.request
        fetch_url = url
        if 'download=1' not in fetch_url:
            fetch_url += ('&download=1' if '?' in fetch_url else '?download=1')
        req = urllib.request.Request(fetch_url, headers={
            'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36'
        })
        with urllib.request.urlopen(req, timeout=30) as resp:
            data = resp.read()
            if data[:4] == b'PK\x03\x04':
                with open(EXCEL_FILE, 'wb') as f:
                    f.write(data)
                print(f"  -> Successfully downloaded fresh {EXCEL_FILE} ({len(data)} bytes) from OneDrive!")
            else:
                print(f"  -> Warning: Downloaded content is not an Excel format (starts with {data[:10]}). Check URL permissions.")
    except Exception as e:
        print(f"  -> Notice: Could not fetch from OneDrive URL: {e}")

def run_sync():
    check_and_fetch_onedrive()
    print(f"[{datetime.datetime.now().strftime('%H:%M:%S')}] Reading {EXCEL_FILE}...")
    try:
        rows, emp_map = parse_excel()
        print(f"  Parsed {len(rows)} valid vehicle sales rows across all divisions.")
        
        for cfg in DASHBOARD_CONFIG:
            html = build_html_page(
                title=cfg['title'],
                scope=cfg['scope'],
                is_national=cfg['national'],
                rows=rows,
                emp_map=emp_map
            )
            out_file = cfg['file']
            with open(out_file, 'w', encoding='utf-8') as f:
                f.write(html)
            count = len(rows) if cfg['national'] else len([r for r in rows if r['d'] == cfg['scope']])
            print(f"  -> Generated {out_file} ({count} vehicles)")
            
        nat_html = build_html_page(
            title='National - Package & Price P&L Dashboard',
            scope='National',
            is_national=True,
            rows=rows,
            emp_map=emp_map
        )
        with open('index.html', 'w', encoding='utf-8') as f:
            f.write(nat_html)
        print("  -> Generated index.html (Default Homepage)")
        
        # Mirror copy to ..\DASHBORD
        mirror_dir = os.path.abspath(os.path.join(os.path.dirname(__file__), '..', 'DASHBORD'))
        if os.path.exists(mirror_dir):
            import shutil, glob
            # Remove any legacy en-dash duplicates from mirror_dir
            for old_f in glob.glob(os.path.join(mirror_dir, '*–*.html')):
                try: os.remove(old_f)
                except: pass
            for f in glob.glob('*.html'):
                if '–' not in f:
                    shutil.copy2(f, os.path.join(mirror_dir, f))
            shutil.copy2('sync_pnl.py', os.path.join(mirror_dir, 'sync_pnl.py'))
            if os.path.exists('HeadOffice_Master_PnL.xlsx'):
                try:
                    shutil.copy2('HeadOffice_Master_PnL.xlsx', os.path.join(mirror_dir, 'HeadOffice_Master_PnL.xlsx'))
                except:
                    pass
            print(f"  -> Mirrored all updated HTML & Excel files to {mirror_dir}")

        auto_push_to_github(rows)

        print(f"[{datetime.datetime.now().strftime('%H:%M:%S')}] Sync complete! All dashboards updated successfully.\n")
    except Exception as e:
        import traceback
        traceback.print_exc()
        print(f"Error during sync: {e}", file=sys.stderr)
        raise e

def find_git_exe():
    import shutil
    git_exe = shutil.which('git')
    if git_exe:
        return git_exe
    for cand in [
        r'C:\src\flutter\bin\mingit\cmd\git.exe',
        r'C:\Program Files\Git\cmd\git.exe',
        r'C:\Program Files (x86)\Git\cmd\git.exe',
    ]:
        if os.path.exists(cand):
            return cand
    return None

def auto_push_to_github(rows):
    if os.environ.get('GITHUB_ACTIONS') == 'true' or '--no-push' in sys.argv:
        return
    repo_dir = os.path.dirname(os.path.abspath(__file__))
    if not os.path.exists(os.path.join(repo_dir, '.git')):
        return
    git_exe = find_git_exe()
    if not git_exe:
        print("  -> Notice: Git not found locally; skipped GitHub auto-push.")
        return

    import subprocess
    env = os.environ.copy()
    env['GIT_TERMINAL_PROMPT'] = '0'
    kwargs = {'cwd': repo_dir, 'env': env, 'capture_output': True, 'text': True, 'timeout': 60}
    if os.name == 'nt':
        kwargs['creationflags'] = getattr(subprocess, 'CREATE_NO_WINDOW', 0x08000000)

    def run_git(*args):
        return subprocess.run([git_exe, *args], **kwargs)

    try:
        run_git('config', '--global', 'credential.helper', 'wincred')

        files_to_stage = [
            'HeadOffice_Master_PnL.xlsx',
            'sync_pnl.py',
            'index.html',
            'National - Package & Price P&L Dashboard.html',
            'Div-1 - Package & Price P&L Dashboard.html',
            'Div-2 - Package & Price P&L Dashboard.html',
            'Div-3 - Package & Price P&L Dashboard.html',
            'Rig-1 - Package & Price P&L Dashboard.html',
            '.gitignore',
            '.github/workflows/main.yml',
        ]
        existing_files = [f for f in files_to_stage if os.path.exists(os.path.join(repo_dir, f))]

        staged_ok = False
        add_res = None
        for _ in range(3):
            add_res = run_git('add', '--', *existing_files)
            if add_res.returncode == 0:
                staged_ok = True
                break
            time.sleep(1.5)
        if not staged_ok:
            print(f"  -> Notice: Could not stage files for GitHub push: {(add_res.stderr or '').strip()}")
            return

        diff_res = run_git('diff', '--cached', '--quiet')
        has_staged_changes = (diff_res.returncode != 0)

        if has_staged_changes:
            div_counts = {}
            for r in rows:
                div_counts[r['d']] = div_counts.get(r['d'], 0) + 1
            div_summary = ', '.join(f"{k}: {v}" for k, v in sorted(div_counts.items()))
            msg = f"Auto-sync P&L Dashboard: {len(rows)} vehicles ({div_summary})"
            commit_res = run_git('commit', '-m', msg)
            if commit_res.returncode != 0:
                print(f"  -> Notice: Git commit skipped/failed: {(commit_res.stderr or '').strip()}")
                return

        push_res = run_git('push', 'origin', 'main')
        if push_res.returncode != 0:
            run_git('fetch', 'origin', 'main')
            run_git('merge', '--no-edit', '-X', 'ours', 'origin/main')
            push_res = run_git('push', 'origin', 'main')

        if push_res.returncode == 0:
            if has_staged_changes:
                print("  -> Pushed latest Excel & dashboards to GitHub (Live site updating in ~30s)!")
            elif 'Everything up-to-date' not in (push_res.stderr or ''):
                print("  -> Synced pending commits to GitHub.")
        else:
            print(f"  -> Warning: GitHub push failed: {(push_res.stderr or push_res.stdout).strip()}")
    except Exception as ex:
        print(f"  -> Notice: GitHub auto-push skipped ({ex})")

def run_sync_with_retry(max_retries=3, delay=2.0):
    for attempt in range(1, max_retries + 1):
        try:
            run_sync()
            return True
        except Exception as e:
            print(f"[{datetime.datetime.now().strftime('%H:%M:%S')}] Sync attempt {attempt}/{max_retries} failed: {e}")
            if attempt < max_retries:
                time.sleep(delay)
    return False

def watch_mode():
    print(f"=== Starting Real-time Auto-Sync Watcher ===")
    print(f"Watching '{EXCEL_FILE}' for changes...")
    print("Press Ctrl+C to stop.\n")
    
    last_mtime = 0
    if os.path.exists(EXCEL_FILE):
        last_mtime = os.path.getmtime(EXCEL_FILE)
    
    run_sync_with_retry()
    
    while True:
        try:
            time.sleep(2)
            if not os.path.exists(EXCEL_FILE):
                continue
            curr_mtime = os.path.getmtime(EXCEL_FILE)
            if curr_mtime != last_mtime:
                time.sleep(1.5)  # wait for Excel file write to finish
                curr_mtime = os.path.getmtime(EXCEL_FILE)
                print(f"[{datetime.datetime.now().strftime('%H:%M:%S')}] Detected change in {EXCEL_FILE}! Triggering sync...")
                success = run_sync_with_retry()
                if success:
                    last_mtime = curr_mtime
        except KeyboardInterrupt:
            print("\nAuto-sync stopped by user.")
            break
        except Exception as e:
            print(f"Watcher error: {e}", file=sys.stderr)
            time.sleep(2)

if __name__ == '__main__':
    if len(sys.argv) > 1 and sys.argv[1] == '--watch':
        watch_mode()
    else:
        run_sync()
