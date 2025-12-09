"""
HYAB Data Cleaner + Analytics + Intelligence
- Data cleaning for Order Book and Sales
- Week-over-week comparison
- Order aging alerts
- Executive summary
- Customer concentration
- YoY comparison
- Churn alerts
- Anomaly detection
- Sales Intelligence Report (NEW)
"""

import streamlit as st
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import re
import base64
from datetime import datetime, timedelta
from io import BytesIO
from collections import defaultdict
import plotly.graph_objects as go
import plotly.express as px

# --- Page Config ---
st.set_page_config(
    page_title="HYAB Data Cleaner",
    page_icon="📊",
    layout="centered",
    initial_sidebar_state="collapsed"
)

# --- Inject Custom Styles ---
st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=Libre+Baskerville:ital@1&family=Source+Sans+3:wght@400;500;600&display=swap');

:root {
    --navy: #1B2A41;
    --navy-dark: #141F30;
    --grey-warm: #F7F6F4;
    --grey-border: #E2E0DC;
    --grey-text: #6B7280;
    --teal: #4A9BA8;
    --success: #2D6A4F;
    --success-light: #D8F3DC;
    --warning: #9A6700;
    --warning-light: #FEF3CD;
    --danger: #9B2C2C;
    --danger-light: #FED7D7;
}

#MainMenu, footer, header, .stDeployButton {display: none !important;}
section[data-testid="stSidebar"] {display: none;}
.stApp {background: var(--grey-warm);}
.block-container {max-width: 720px !important; padding: 0 1rem 4rem 1rem !important;}

.hyab-header {
    background: var(--navy);
    padding: 14px 24px;
    margin: -1rem -1rem 1.5rem -1rem;
    display: flex;
    align-items: center;
    gap: 12px;
    font-family: 'Source Sans 3', sans-serif;
}
.hyab-header .brand-mark {color: var(--teal); font-size: 22px;}
.hyab-header .brand-text {color: white; font-size: 13px; font-weight: 600; letter-spacing: 0.12em;}
.hyab-header .brand-divider {color: rgba(255,255,255,0.25); margin: 0 4px;}
.hyab-header .brand-page {color: rgba(255,255,255,0.7); font-size: 13px;}

.page-title {
    font-family: 'Libre Baskerville', Georgia, serif;
    font-size: 26px;
    font-style: italic;
    font-weight: 400;
    color: var(--navy);
    margin: 0 0 20px 0;
}

.section-label {
    font-size: 11px;
    font-weight: 600;
    letter-spacing: 0.08em;
    text-transform: uppercase;
    color: var(--grey-text);
    margin: 0 0 10px 0;
}

div[data-testid="stRadio"] > div {
    flex-direction: row !important;
    gap: 0 !important;
    background: white;
    border: 1px solid var(--grey-border);
    padding: 3px;
    width: fit-content;
}
div[data-testid="stRadio"] > div > label {
    padding: 8px 18px !important;
    margin: 0 !important;
    border-radius: 0 !important;
    font-size: 13px !important;
    font-weight: 500 !important;
    background: transparent !important;
}
div[data-testid="stRadio"] > div > label[data-checked="true"] {
    background: var(--navy) !important;
    color: white !important;
}
div[data-testid="stRadio"] > label {display: none !important;}

input[type="number"], .stNumberInput input {
    border: 1px solid var(--grey-border) !important;
    border-radius: 0 !important;
    font-size: 15px !important;
    height: 42px !important;
    text-align: right !important;
}
input:focus {border-color: var(--navy) !important; box-shadow: none !important;}

section[data-testid="stFileUploader"] {
    border: 2px dashed var(--grey-border) !important;
    border-radius: 0 !important;
    background: white !important;
}
section[data-testid="stFileUploader"]:hover {border-color: var(--navy) !important;}

.stButton > button {
    background: var(--navy) !important;
    color: white !important;
    border: none !important;
    border-radius: 0 !important;
    font-size: 14px !important;
    font-weight: 600 !important;
    height: 48px !important;
    width: 100% !important;
}
.stButton > button:hover {background: var(--navy-dark) !important;}
.stButton > button:disabled {background: var(--grey-border) !important; color: var(--grey-text) !important;}

.stDownloadButton > button {
    background: var(--success) !important;
    color: white !important;
    border: none !important;
    border-radius: 0 !important;
    font-size: 14px !important;
    font-weight: 600 !important;
    height: 48px !important;
}
.stDownloadButton > button:hover {background: #245840 !important;}

div[data-testid="stMetric"] {
    background: var(--grey-warm);
    padding: 16px;
    border-left: 3px solid var(--navy);
}
div[data-testid="stMetric"] label {
    font-size: 11px !important;
    text-transform: uppercase !important;
    letter-spacing: 0.05em !important;
    color: var(--grey-text) !important;
}
div[data-testid="stMetric"] [data-testid="stMetricValue"] {
    font-size: 24px !important;
    font-weight: 600 !important;
    color: var(--navy) !important;
}

.alert-grid {display: grid; grid-template-columns: repeat(4, 1fr); gap: 8px; margin: 12px 0;}
.alert-box {padding: 14px 10px; font-size: 12px; font-weight: 500; text-align: center;}
.alert-box .icon {font-size: 18px; display: block; margin-bottom: 4px;}
.alert-success {background: var(--success-light); color: var(--success);}
.alert-warning {background: var(--warning-light); color: var(--warning);}
.alert-danger {background: var(--danger-light); color: var(--danger);}

.success-banner {
    display: flex; align-items: center; gap: 8px;
    padding: 10px 14px;
    background: var(--success-light);
    color: var(--success);
    font-size: 12px; font-weight: 600;
    letter-spacing: 0.05em;
    text-transform: uppercase;
    margin-bottom: 16px;
}

.info-notice {
    display: flex; align-items: center; gap: 10px;
    padding: 12px 14px;
    background: var(--grey-warm);
    border-left: 3px solid var(--grey-text);
    font-size: 13px;
    color: var(--grey-text);
    margin-top: 12px;
}

.stSuccess, .stInfo {background: var(--success-light) !important; color: var(--success) !important; border-radius: 0 !important; border-left: 3px solid var(--success) !important;}
.stWarning {background: var(--warning-light) !important; color: var(--warning) !important; border-radius: 0 !important; border-left: 3px solid var(--warning) !important;}
.stError {background: var(--danger-light) !important; color: var(--danger) !important; border-radius: 0 !important; border-left: 3px solid var(--danger) !important;}
.streamlit-expanderHeader {background: var(--grey-warm) !important; border-radius: 0 !important;}
hr {border-color: var(--grey-border) !important;}

@media (max-width: 640px) {.alert-grid {grid-template-columns: repeat(2, 1fr);}}
</style>

<div class="hyab-header">
    <span class="brand-mark">‹</span>
    <span class="brand-text">HYAB</span>
    <span class="brand-divider">/</span>
    <span class="brand-page">Data Cleaner</span>
</div>
""", unsafe_allow_html=True)

def _page_title(text):
    st.markdown(f'<h1 class="page-title">{text}</h1>', unsafe_allow_html=True)

def _section_label(text):
    st.markdown(f'<p class="section-label">{text}</p>', unsafe_allow_html=True)

def _success_banner():
    st.markdown('<div class="success-banner">✓ Done</div>', unsafe_allow_html=True)

def _info_notice(text):
    st.markdown(f'<div class="info-notice">→ {text}</div>', unsafe_allow_html=True)

def _alert_grid(alerts):
    html = '<div class="alert-grid">'
    for a in alerts:
        html += f'<div class="alert-box alert-{a["status"]}"><span class="icon">{a["icon"]}</span>{a["text"]}</div>'
    html += '</div>'
    st.markdown(html, unsafe_allow_html=True)

def _dashboard_button(html_content):
    """Render a button that opens dashboard in new tab."""
    import streamlit.components.v1 as components
    
    # Encode HTML as base64 data URL (works inside component iframe, bypasses Streamlit sanitization)
    html_b64 = base64.b64encode(html_content.encode()).decode()
    
    components.html(f'''
    <a href="data:text/html;base64,{html_b64}" target="_blank" style="
        display: block;
        width: 100%;
        padding: 0.6rem 1rem;
        background: #1F4E79;
        color: white;
        text-decoration: none;
        border-radius: 6px;
        text-align: center;
        font-weight: 500;
        font-size: 14px;
        font-family: 'Source Sans 3', -apple-system, sans-serif;
        box-sizing: border-box;
    " onmouseover="this.style.background='#245A8C'" onmouseout="this.style.background='#1F4E79'">
        📊 Open Dashboard
    </a>
    ''', height=45)

# --- Styles ---
HEADER_FILL = PatternFill(start_color='1F4E79', end_color='1F4E79', fill_type='solid')
HEADER_FONT = Font(bold=True, color='FFFFFF')
HIGHLIGHT_FILL = PatternFill(start_color='FFF2CC', end_color='FFF2CC', fill_type='solid')
ALERT_FILL = PatternFill(start_color='FCE4D6', end_color='FCE4D6', fill_type='solid')
SUCCESS_FILL = PatternFill(start_color='E2EFDA', end_color='E2EFDA', fill_type='solid')
WARNING_FILL = PatternFill(start_color='FFF2CC', end_color='FFF2CC', fill_type='solid')
GREEN_FONT = Font(color='006600', bold=True)
RED_FONT = Font(bold=True, color='CC0000')
BOLD_FONT = Font(bold=True)
TITLE_FONT = Font(bold=True, size=14)
SUBTITLE_FONT = Font(bold=True, size=11)

DEFAULT_FX_RATES = {'SEK': 1.0, 'EUR': 11.20, 'USD': 10.50, 'GBP': 13.30}


# =============================================================================
# HELPER FUNCTIONS
# =============================================================================

def clean_amount_with_currency(raw_value):
    """Parse amounts like '3 800.00 SEK' or '5 211.00 EUR'"""
    if raw_value is None:
        return None, None
    
    raw = str(raw_value).strip()
    match = re.match(r'([\d\s\xa0\.,]+)\s*(SEK|EUR|USD|GBP)?', raw, re.IGNORECASE)
    if not match:
        return None, None
    
    amount_str = match.group(1).replace('\xa0', '').replace(' ', '')
    currency = match.group(2).upper() if match.group(2) else 'SEK'
    
    if re.search(r',\d{2}$', amount_str):
        amount_str = amount_str.replace('.', '').replace(',', '.')
    else:
        amount_str = amount_str.replace(',', '')
    
    try:
        amount = float(amount_str)
    except ValueError:
        return None, None
    
    return amount, currency


def clean_number(raw_value):
    """Clean numbers with non-breaking spaces."""
    if raw_value is None:
        return None
    
    raw = str(raw_value).strip()
    if raw.endswith('%'):
        return raw
    if raw in ['', 'n/a', 'None', '-']:
        return None
    
    cleaned = raw.replace('\xa0', '').replace(' ', '')
    if re.search(r',\d{2}$', cleaned):
        cleaned = cleaned.replace('.', '').replace(',', '.')
    else:
        cleaned = cleaned.replace(',', '')
    
    try:
        return float(cleaned)
    except ValueError:
        return raw


def style_header(ws, headers, row=1):
    """Apply header styling."""
    for col, header in enumerate(headers, 1):
        cell = ws.cell(row, col, header)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(horizontal='center')


def to_excel_bytes(workbook):
    """Convert workbook to bytes for download."""
    buffer = BytesIO()
    workbook.save(buffer)
    buffer.seek(0)
    return buffer


def format_sek(amount):
    """Format number as SEK string."""
    if abs(amount) >= 1_000_000:
        return f"{amount/1_000_000:.1f}M"
    elif abs(amount) >= 1_000:
        return f"{amount/1_000:.0f}k"
    else:
        return f"{amount:.0f}"


# =============================================================================
# ORDER BOOK PARSING
# =============================================================================

def parse_order_book(ws_raw, fx_rates):
    """Parse raw order book into list of order dicts."""
    orders = []
    
    for row in range(2, ws_raw.max_row + 1):
        belopp, valuta = clean_amount_with_currency(ws_raw.cell(row, 6).value)
        if belopp is None:
            continue
        
        orderdatum = ws_raw.cell(row, 2).value
        if isinstance(orderdatum, datetime):
            order_date = orderdatum
        else:
            order_date = None
        
        rate = fx_rates.get(valuta, 1.0)
        belopp_sek = round(belopp * rate, 2)
        
        orders.append({
            'ordernr': ws_raw.cell(row, 1).value,
            'orderdatum': order_date,
            'kundnamn': ws_raw.cell(row, 3).value,
            'kund': ws_raw.cell(row, 3).value,  # Alias for dashboard compatibility
            'status': ws_raw.cell(row, 4).value,
            'fakt_status': ws_raw.cell(row, 5).value or '',
            'belopp': belopp,
            'valuta': valuta,
            'belopp_sek': belopp_sek,
        })
    
    return orders


# =============================================================================
# ANALYTICS FUNCTIONS
# =============================================================================

def analyze_order_aging(orders, today=None):
    """Find orders that are getting stale (>3 months old)."""
    if today is None:
        today = datetime.now()
    
    aging_alerts = []
    for order in orders:
        if order['orderdatum'] is None:
            continue
        
        days_old = (today - order['orderdatum']).days
        if days_old > 90:  # 3 months
            aging_alerts.append({
                'ordernr': order['ordernr'],
                'kundnamn': order['kundnamn'],
                'orderdatum': order['orderdatum'],
                'days_old': days_old,
                'months_old': days_old // 30,
                'belopp_sek': order['belopp_sek'],
            })
    
    return sorted(aging_alerts, key=lambda x: x['days_old'], reverse=True)


def analyze_customer_concentration(orders):
    """Calculate customer concentration risk."""
    customer_totals = defaultdict(float)
    for order in orders:
        customer_totals[order['kundnamn']] += order['belopp_sek']
    
    total = sum(customer_totals.values())
    if total == 0:
        return [], 0, 0
    
    sorted_customers = sorted(customer_totals.items(), key=lambda x: x[1], reverse=True)
    top_5 = [(name, amt, amt/total*100) for name, amt in sorted_customers[:5]]
    top_3_pct = sum(amt for _, amt in sorted_customers[:3]) / total * 100
    top_1_pct = sorted_customers[0][1] / total * 100 if sorted_customers else 0
    
    return top_5, top_3_pct, top_1_pct


def analyze_week_over_week(current_orders, previous_orders):
    """Compare current week to previous week."""
    current_ids = {o['ordernr'] for o in current_orders}
    previous_ids = {o['ordernr'] for o in previous_orders}
    
    new_ids = current_ids - previous_ids
    new_orders = [o for o in current_orders if o['ordernr'] in new_ids]
    
    closed_ids = previous_ids - current_ids
    closed_orders = [o for o in previous_orders if o['ordernr'] in closed_ids]
    
    unchanged_ids = current_ids & previous_ids
    unchanged_orders = [o for o in current_orders if o['ordernr'] in unchanged_ids]
    
    new_total = sum(o['belopp_sek'] for o in new_orders)
    closed_total = sum(o['belopp_sek'] for o in closed_orders)
    unchanged_total = sum(o['belopp_sek'] for o in unchanged_orders)
    
    stale_unchanged = []
    today = datetime.now()
    for order in unchanged_orders:
        if order['orderdatum'] and (today - order['orderdatum']).days > 28:
            stale_unchanged.append(order)
    
    return {
        'new': {'count': len(new_orders), 'total': new_total, 'orders': new_orders},
        'closed': {'count': len(closed_orders), 'total': closed_total, 'orders': closed_orders},
        'unchanged': {'count': len(unchanged_orders), 'total': unchanged_total, 'orders': unchanged_orders},
        'stale_unchanged': stale_unchanged,
        'net_count': len(new_orders) - len(closed_orders),
        'net_amount': new_total - closed_total,
    }


def detect_order_anomalies(orders):
    """Detect unusual patterns in orders."""
    anomalies = []
    customer_orders = defaultdict(list)
    for order in orders:
        customer_orders[order['kundnamn']].append(order)
    
    for order in orders:
        kund = order['kundnamn']
        kund_orders = customer_orders[kund]
        
        if len(kund_orders) > 1:
            other_amounts = [o['belopp_sek'] for o in kund_orders if o['ordernr'] != order['ordernr']]
            if other_amounts:
                avg = sum(other_amounts) / len(other_amounts)
                
                if order['belopp_sek'] < avg * 0.25:
                    anomalies.append({
                        'type': 'unusually_small',
                        'ordernr': order['ordernr'],
                        'kundnamn': kund,
                        'belopp_sek': order['belopp_sek'],
                        'avg': avg,
                        'message': f"Unusually small: {format_sek(order['belopp_sek'])} SEK (normally ~{format_sek(avg)} SEK)"
                    })
                elif order['belopp_sek'] > avg * 4:
                    anomalies.append({
                        'type': 'unusually_large',
                        'ordernr': order['ordernr'],
                        'kundnamn': kund,
                        'belopp_sek': order['belopp_sek'],
                        'avg': avg,
                        'message': f"Unusually large: {format_sek(order['belopp_sek'])} SEK (normally ~{format_sek(avg)} SEK)"
                    })
        
        same_day_orders = [o for o in kund_orders 
                          if o['orderdatum'] == order['orderdatum'] 
                          and o['ordernr'] != order['ordernr']]
        if same_day_orders:
            key = (kund, order['orderdatum'])
            if not any(a.get('key') == key for a in anomalies):
                anomalies.append({
                    'type': 'same_day',
                    'ordernr': order['ordernr'],
                    'kundnamn': kund,
                    'key': key,
                    'message': f"Multiple orders same day ({len(same_day_orders)+1} orders)"
                })
    
    return anomalies


def analyze_large_orders(orders, threshold=100000):
    """Find orders above threshold."""
    return sorted(
        [o for o in orders if o['belopp_sek'] > threshold],
        key=lambda x: x['belopp_sek'],
        reverse=True
    )


# =============================================================================
# SALES INTELLIGENCE - NEW
# =============================================================================

def parse_sales_master(wb):
    """
    Parse Sales_work_file.xlsx master file.
    
    Expected structure:
    - Sheet: 'Försäljning per kund' (Sales by customer)
    - Col 2: Customer name (Kund)
    - Col 89: LTM 25-nov (current 12 months)
    - Col 78: LTM 24-dec (previous year comparison)
    - Col 52: FY24
    """
    if 'Försäljning per kund' not in wb.sheetnames:
        return None, "Could not find 'Försäljning per kund' sheet"
    
    ws = wb['Försäljning per kund']
    
    # Detect LTM columns dynamically by looking at headers
    ltm_now_col = None
    ltm_prev_col = None
    
    # Scan for LTM columns (they should be near the end)
    for col in range(80, min(ws.max_column + 1, 100)):
        header = ws.cell(1, col).value
        if header:
            header_str = str(header).lower()
            if 'ltm' in header_str and '25' in header_str:
                ltm_now_col = col
            elif 'ltm' in header_str and '24' in header_str and ltm_prev_col is None:
                ltm_prev_col = col
    
    # Fallback to hardcoded if detection fails
    if ltm_now_col is None:
        ltm_now_col = 89
    if ltm_prev_col is None:
        ltm_prev_col = 78
    
    customers = []
    for row in range(2, ws.max_row + 1):
        kund = ws.cell(row, 2).value
        if not kund or kund == 'Summa':
            continue
        
        ltm_now = ws.cell(row, ltm_now_col).value or 0
        ltm_prev = ws.cell(row, ltm_prev_col).value or 0
        
        if not isinstance(ltm_now, (int, float)):
            ltm_now = 0
        if not isinstance(ltm_prev, (int, float)):
            ltm_prev = 0
        
        customers.append({
            'kund': kund,
            'ltm_now': ltm_now,
            'ltm_prev': ltm_prev,
            'change': ltm_now - ltm_prev,
        })
    
    return customers, None


def analyze_sales_intelligence(customers):
    """Analyze customer data for intelligence report."""
    
    # Calculate totals
    total_now = sum(c['ltm_now'] for c in customers)
    total_prev = sum(c['ltm_prev'] for c in customers)
    total_change = total_now - total_prev
    pct_change = (total_change / total_prev * 100) if total_prev > 0 else 0
    
    # Categorize customers
    active = [c for c in customers if c['ltm_now'] > 0]
    churned = [c for c in customers if c['ltm_prev'] > 50000 and c['ltm_now'] == 0]
    declining = [c for c in customers if c['ltm_prev'] > c['ltm_now'] > 0 and c['change'] < -20000]
    growing = [c for c in customers if c['change'] > 20000]
    new_customers = [c for c in customers if c['ltm_prev'] == 0 and c['ltm_now'] > 10000]
    
    # Calculate revenue impacts
    churn_revenue = sum(c['ltm_prev'] for c in churned)
    decline_revenue = sum(abs(c['change']) for c in declining)
    growth_revenue = sum(c['change'] for c in growing)
    new_revenue = sum(c['ltm_now'] for c in new_customers)
    
    # Customer concentration
    sorted_cust = sorted(active, key=lambda x: x['ltm_now'], reverse=True)
    top10_rev = sum(c['ltm_now'] for c in sorted_cust[:10])
    top20_rev = sum(c['ltm_now'] for c in sorted_cust[:20])
    
    return {
        'total_now': total_now,
        'total_prev': total_prev,
        'total_change': total_change,
        'pct_change': pct_change,
        'active': active,
        'churned': sorted(churned, key=lambda x: x['ltm_prev'], reverse=True),
        'declining': sorted(declining, key=lambda x: x['change']),
        'growing': sorted(growing, key=lambda x: x['change'], reverse=True),
        'new_customers': sorted(new_customers, key=lambda x: x['ltm_now'], reverse=True),
        'churn_revenue': churn_revenue,
        'decline_revenue': decline_revenue,
        'growth_revenue': growth_revenue,
        'new_revenue': new_revenue,
        'top10_pct': (top10_rev / total_now * 100) if total_now > 0 else 0,
        'top20_pct': (top20_rev / total_now * 100) if total_now > 0 else 0,
        'top20': sorted_cust[:20],
    }


def create_intelligence_report(analysis):
    """Create Excel intelligence report."""
    wb = openpyxl.Workbook()
    
    # --- Sheet 1: Summary ---
    ws1 = wb.active
    ws1.title = 'Summary'
    
    ws1['A1'] = 'HYAB SALES INTELLIGENCE'
    ws1['A1'].font = TITLE_FONT
    ws1['A2'] = f'Generated: {datetime.now().strftime("%Y-%m-%d %H:%M")}'
    ws1['A3'] = 'Period: LTM comparison (rolling 12 months)'
    
    row = 5
    ws1.cell(row, 1, 'HEADLINE').font = SUBTITLE_FONT
    row += 1
    ws1.cell(row, 1, 'Total LTM Sales:')
    ws1.cell(row, 2, f"{analysis['total_now']:,.0f} SEK")
    row += 1
    ws1.cell(row, 1, 'Change vs Last Year:')
    cell = ws1.cell(row, 2, f"{analysis['total_change']:+,.0f} SEK ({analysis['pct_change']:+.1f}%)")
    cell.font = GREEN_FONT if analysis['total_change'] >= 0 else RED_FONT
    row += 2
    
    ws1.cell(row, 1, 'CUSTOMER COUNTS').font = SUBTITLE_FONT
    row += 1
    ws1.cell(row, 1, 'Active:')
    ws1.cell(row, 2, len(analysis['active']))
    row += 1
    ws1.cell(row, 1, 'Growing (>20k):')
    ws1.cell(row, 2, len(analysis['growing']))
    ws1.cell(row, 2).font = GREEN_FONT
    row += 1
    ws1.cell(row, 1, 'Declining (>20k):')
    ws1.cell(row, 2, len(analysis['declining']))
    ws1.cell(row, 2).font = RED_FONT if analysis['declining'] else None
    row += 1
    ws1.cell(row, 1, 'Churned (>50k→0):')
    ws1.cell(row, 2, len(analysis['churned']))
    ws1.cell(row, 2).font = RED_FONT if analysis['churned'] else None
    row += 1
    ws1.cell(row, 1, 'New (>10k):')
    ws1.cell(row, 2, len(analysis['new_customers']))
    ws1.cell(row, 2).font = GREEN_FONT if analysis['new_customers'] else None
    row += 2
    
    ws1.cell(row, 1, 'REVENUE IMPACT').font = SUBTITLE_FONT
    row += 1
    ws1.cell(row, 1, 'Lost to churn:')
    ws1.cell(row, 2, f"-{analysis['churn_revenue']:,.0f} SEK")
    ws1.cell(row, 2).font = RED_FONT
    row += 1
    ws1.cell(row, 1, 'Lost to decline:')
    ws1.cell(row, 2, f"-{analysis['decline_revenue']:,.0f} SEK")
    ws1.cell(row, 2).font = RED_FONT
    row += 1
    ws1.cell(row, 1, 'Gained from growth:')
    ws1.cell(row, 2, f"+{analysis['growth_revenue']:,.0f} SEK")
    ws1.cell(row, 2).font = GREEN_FONT
    row += 1
    ws1.cell(row, 1, 'New customer revenue:')
    ws1.cell(row, 2, f"+{analysis['new_revenue']:,.0f} SEK")
    ws1.cell(row, 2).font = GREEN_FONT
    row += 2
    
    ws1.cell(row, 1, 'CONCENTRATION').font = SUBTITLE_FONT
    row += 1
    ws1.cell(row, 1, 'Top 10 customers:')
    ws1.cell(row, 2, f"{analysis['top10_pct']:.1f}% of revenue")
    row += 1
    ws1.cell(row, 1, 'Top 20 customers:')
    ws1.cell(row, 2, f"{analysis['top20_pct']:.1f}% of revenue")
    
    ws1.column_dimensions['A'].width = 22
    ws1.column_dimensions['B'].width = 22
    
    # --- Sheet 2: Churned ---
    ws2 = wb.create_sheet('⚠️ Churned')
    ws2['A1'] = f"CHURNED CUSTOMERS ({len(analysis['churned'])})"
    ws2['A1'].font = TITLE_FONT
    ws2['A2'] = f"Lost revenue: {analysis['churn_revenue']:,.0f} SEK"
    ws2['A2'].font = RED_FONT
    
    row = 4
    for col, h in enumerate(['Customer', 'Was (LTM)', 'Now', 'Lost'], 1):
        cell = ws2.cell(row, col, h)
        cell.font = HEADER_FONT
        cell.fill = ALERT_FILL
    row += 1
    
    for c in analysis['churned']:
        ws2.cell(row, 1, c['kund'])
        ws2.cell(row, 2, c['ltm_prev'])
        ws2.cell(row, 3, c['ltm_now'])
        ws2.cell(row, 4, c['ltm_prev'])
        ws2.cell(row, 4).font = RED_FONT
        row += 1
    
    ws2.column_dimensions['A'].width = 40
    ws2.column_dimensions['B'].width = 15
    ws2.column_dimensions['C'].width = 10
    ws2.column_dimensions['D'].width = 15
    
    # --- Sheet 3: Declining ---
    ws3 = wb.create_sheet('⚠️ Declining')
    ws3['A1'] = f"DECLINING CUSTOMERS ({len(analysis['declining'])})"
    ws3['A1'].font = TITLE_FONT
    ws3['A2'] = f"Revenue at risk: {analysis['decline_revenue']:,.0f} SEK"
    
    row = 4
    for col, h in enumerate(['Customer', 'Now (LTM)', 'Was (LTM)', 'Change', '%'], 1):
        cell = ws3.cell(row, col, h)
        cell.font = HEADER_FONT
        cell.fill = WARNING_FILL
    row += 1
    
    for c in analysis['declining']:
        pct = (c['change'] / c['ltm_prev'] * 100) if c['ltm_prev'] > 0 else 0
        ws3.cell(row, 1, c['kund'])
        ws3.cell(row, 2, c['ltm_now'])
        ws3.cell(row, 3, c['ltm_prev'])
        ws3.cell(row, 4, c['change'])
        ws3.cell(row, 4).font = RED_FONT
        ws3.cell(row, 5, f"{pct:.0f}%")
        row += 1
    
    ws3.column_dimensions['A'].width = 40
    ws3.column_dimensions['B'].width = 15
    ws3.column_dimensions['C'].width = 15
    ws3.column_dimensions['D'].width = 15
    ws3.column_dimensions['E'].width = 8
    
    # --- Sheet 4: Growing ---
    ws4 = wb.create_sheet('✅ Growing')
    ws4['A1'] = f"GROWING CUSTOMERS ({len(analysis['growing'])})"
    ws4['A1'].font = TITLE_FONT
    ws4['A2'] = f"Growth revenue: +{analysis['growth_revenue']:,.0f} SEK"
    ws4['A2'].font = GREEN_FONT
    
    row = 4
    for col, h in enumerate(['Customer', 'Now (LTM)', 'Was (LTM)', 'Growth', '%'], 1):
        cell = ws4.cell(row, col, h)
        cell.font = HEADER_FONT
        cell.fill = SUCCESS_FILL
    row += 1
    
    for c in analysis['growing']:
        pct = (c['change'] / c['ltm_prev'] * 100) if c['ltm_prev'] > 0 else 100
        ws4.cell(row, 1, c['kund'])
        ws4.cell(row, 2, c['ltm_now'])
        ws4.cell(row, 3, c['ltm_prev'])
        ws4.cell(row, 4, c['change'])
        ws4.cell(row, 4).font = GREEN_FONT
        ws4.cell(row, 5, f"+{pct:.0f}%" if pct < 1000 else "NEW")
        row += 1
    
    ws4.column_dimensions['A'].width = 40
    ws4.column_dimensions['B'].width = 15
    ws4.column_dimensions['C'].width = 15
    ws4.column_dimensions['D'].width = 15
    ws4.column_dimensions['E'].width = 8
    
    # --- Sheet 5: New Customers ---
    ws5 = wb.create_sheet('🆕 New')
    ws5['A1'] = f"NEW CUSTOMERS ({len(analysis['new_customers'])})"
    ws5['A1'].font = TITLE_FONT
    ws5['A2'] = f"New revenue: +{analysis['new_revenue']:,.0f} SEK"
    ws5['A2'].font = GREEN_FONT
    
    row = 4
    for col, h in enumerate(['Customer', 'Revenue (LTM)'], 1):
        cell = ws5.cell(row, col, h)
        cell.font = HEADER_FONT
        cell.fill = SUCCESS_FILL
    row += 1
    
    for c in analysis['new_customers']:
        ws5.cell(row, 1, c['kund'])
        ws5.cell(row, 2, c['ltm_now'])
        row += 1
    
    ws5.column_dimensions['A'].width = 40
    ws5.column_dimensions['B'].width = 15
    
    # --- Sheet 6: Top 20 ---
    ws6 = wb.create_sheet('Top 20')
    ws6['A1'] = 'TOP 20 CUSTOMERS'
    ws6['A1'].font = TITLE_FONT
    ws6['A2'] = f"{analysis['top20_pct']:.1f}% of total revenue"
    
    row = 4
    for col, h in enumerate(['#', 'Customer', 'LTM Now', 'Change', '% Total'], 1):
        cell = ws6.cell(row, col, h)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
    row += 1
    
    total_now = analysis['total_now']
    for i, c in enumerate(analysis['top20'], 1):
        ws6.cell(row, 1, i)
        ws6.cell(row, 2, c['kund'])
        ws6.cell(row, 3, c['ltm_now'])
        ws6.cell(row, 4, c['change'])
        ws6.cell(row, 4).font = GREEN_FONT if c['change'] > 0 else (RED_FONT if c['change'] < 0 else None)
        ws6.cell(row, 5, f"{c['ltm_now']/total_now*100:.1f}%" if total_now > 0 else "0%")
        row += 1
    
    ws6.column_dimensions['A'].width = 5
    ws6.column_dimensions['B'].width = 40
    ws6.column_dimensions['C'].width = 15
    ws6.column_dimensions['D'].width = 15
    ws6.column_dimensions['E'].width = 10
    
    return wb


def create_html_dashboard(analysis):
    """Generate interactive HTML dashboard from analysis data."""
    
    # Format numbers for display
    def fmt(n):
        if abs(n) >= 1_000_000:
            return f"{n/1_000_000:.1f}M"
        elif abs(n) >= 1_000:
            return f"{n/1_000:.0f}k"
        else:
            return f"{n:.0f}"
    
    def fmt_full(n):
        return f"{n:,.0f}"
    
    # Calculate bar heights for waterfall chart (max 160px)
    max_val = max(analysis['total_prev'], analysis['total_now'], 
                  analysis['churn_revenue'], analysis['decline_revenue'],
                  analysis['growth_revenue'], analysis['new_revenue'])
    scale = 160 / max_val if max_val > 0 else 1
    
    # Generate churned rows HTML
    churned_rows = ""
    for c in analysis['churned'][:7]:
        churned_rows += f'''
        <tr>
            <td class="customer-name">{c['kund']}</td>
            <td>{fmt_full(c['ltm_prev'])}</td>
            <td class="negative">-{fmt_full(c['ltm_prev'])}</td>
        </tr>'''
    churned_more = len(analysis['churned']) - 7
    
    # Generate declining rows HTML
    declining_rows = ""
    for c in analysis['declining'][:7]:
        pct = int((c['change'] / c['ltm_prev'] * 100)) if c['ltm_prev'] > 0 else 0
        declining_rows += f'''
        <tr>
            <td class="customer-name">{c['kund']}</td>
            <td>{fmt_full(c['ltm_now'])}</td>
            <td>{fmt_full(c['ltm_prev'])}</td>
            <td class="negative">{fmt_full(c['change'])} ({pct}%)</td>
        </tr>'''
    declining_more = len(analysis['declining']) - 7
    
    # Generate growing rows HTML
    growing_rows = ""
    for c in analysis['growing'][:7]:
        pct = int((c['change'] / c['ltm_prev'] * 100)) if c['ltm_prev'] > 0 else 100
        growing_rows += f'''
        <tr>
            <td class="customer-name">{c['kund']}</td>
            <td>{fmt_full(c['ltm_now'])}</td>
            <td>{fmt_full(c['ltm_prev'])}</td>
            <td class="positive">+{fmt_full(c['change'])}</td>
        </tr>'''
    growing_more = len(analysis['growing']) - 7
    
    # Generate new customer rows HTML
    new_rows = ""
    for c in analysis['new_customers'][:7]:
        new_rows += f'''
        <tr>
            <td class="customer-name">{c['kund']}</td>
            <td class="positive">{fmt_full(c['ltm_now'])}</td>
        </tr>'''
    new_more = len(analysis['new_customers']) - 7
    
    # Generate top 20 rows HTML
    top20_rows = ""
    total_now = analysis['total_now']
    for i, c in enumerate(analysis['top20'][:10], 1):
        change_class = "positive" if c['change'] > 0 else ("negative" if c['change'] < 0 else "")
        change_sign = "+" if c['change'] > 0 else ""
        pct_total = (c['ltm_now'] / total_now * 100) if total_now > 0 else 0
        top20_rows += f'''
        <tr>
            <td class="rank-cell">{i}</td>
            <td>{c['kund']}</td>
            <td>{fmt_full(c['ltm_now'])}</td>
            <td class="{change_class}">{change_sign}{fmt_full(c['change'])}</td>
            <td>{pct_total:.1f}%</td>
        </tr>'''
    
    # Determine health status
    net_movement = analysis['growth_revenue'] + analysis['new_revenue'] - analysis['churn_revenue'] - analysis['decline_revenue']
    if net_movement > 500000:
        health_text = "Strong momentum with net customer growth exceeding losses"
        health_gradient = "rgba(22, 163, 74, 0.05)"
        health_border = "var(--green-growing)"
    elif net_movement > 0:
        health_text = "Modest growth with gains slightly outpacing losses"
        health_gradient = "rgba(22, 163, 74, 0.05)"
        health_border = "var(--green-growing)"
    elif net_movement > -500000:
        health_text = "Slight headwinds with losses marginally exceeding gains"
        health_gradient = "rgba(249, 115, 22, 0.05)"
        health_border = "var(--orange-declining)"
    else:
        health_text = "Significant pressure requiring immediate attention"
        health_gradient = "rgba(220, 38, 38, 0.05)"
        health_border = "var(--red-churned)"
    
    html = f'''<!DOCTYPE html>
<html lang="en">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>HYAB Sales Intelligence Dashboard</title>
    <link href="https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700&family=JetBrains+Mono:wght@500&display=swap" rel="stylesheet">
    <style>
        :root {{
            --bg-primary: #0F172A;
            --bg-card: #1E293B;
            --bg-card-hover: #334155;
            --text-primary: #F8FAFC;
            --text-secondary: #94A3B8;
            --text-muted: #64748B;
            --border: #334155;
            
            --red-churned: #DC2626;
            --red-churned-bg: rgba(220, 38, 38, 0.15);
            --orange-declining: #F97316;
            --orange-declining-bg: rgba(249, 115, 22, 0.15);
            --green-growing: #16A34A;
            --green-growing-bg: rgba(22, 163, 74, 0.15);
            --teal-new: #0EA5E9;
            --teal-new-bg: rgba(14, 165, 233, 0.15);
            --indigo-top: #6366F1;
            --indigo-top-bg: rgba(99, 102, 241, 0.15);
            
            --positive: #22C55E;
            --negative: #EF4444;
        }}
        
        * {{ margin: 0; padding: 0; box-sizing: border-box; }}
        
        body {{
            font-family: 'Inter', -apple-system, BlinkMacSystemFont, sans-serif;
            background: var(--bg-primary);
            color: var(--text-primary);
            line-height: 1.5;
            min-height: 100vh;
        }}
        
        .dashboard {{ max-width: 1400px; margin: 0 auto; padding: 2rem; }}
        
        .header {{
            display: flex;
            justify-content: space-between;
            align-items: flex-start;
            margin-bottom: 2rem;
            padding-bottom: 1.5rem;
            border-bottom: 1px solid var(--border);
        }}
        
        .header-left h1 {{
            font-size: 1.75rem;
            font-weight: 700;
            letter-spacing: -0.025em;
            margin-bottom: 0.25rem;
        }}
        
        .header-left .period {{ color: var(--text-secondary); font-size: 0.9rem; }}
        .header-right {{ text-align: right; color: var(--text-muted); font-size: 0.8rem; }}
        
        .summary-strip {{
            display: grid;
            grid-template-columns: repeat(4, 1fr);
            gap: 1rem;
            margin-bottom: 2.5rem;
        }}
        
        .summary-card {{
            background: var(--bg-card);
            border-radius: 12px;
            padding: 1.25rem;
            border: 1px solid var(--border);
        }}
        
        .summary-card .label {{
            font-size: 0.75rem;
            text-transform: uppercase;
            letter-spacing: 0.05em;
            color: var(--text-secondary);
            margin-bottom: 0.5rem;
        }}
        
        .summary-card .value {{
            font-size: 1.5rem;
            font-weight: 700;
            font-family: 'JetBrains Mono', monospace;
        }}
        
        .summary-card .subvalue {{
            font-size: 0.85rem;
            color: var(--text-secondary);
            margin-top: 0.25rem;
        }}
        
        .summary-card.highlight {{
            background: linear-gradient(135deg, var(--bg-card) 0%, rgba(99, 102, 241, 0.1) 100%);
            border-color: var(--indigo-top);
        }}
        
        .positive {{ color: var(--positive); }}
        .negative {{ color: var(--negative); }}
        
        .revenue-bridge {{
            background: var(--bg-card);
            border-radius: 16px;
            padding: 2rem;
            margin-bottom: 2.5rem;
            border: 1px solid var(--border);
        }}
        
        .revenue-bridge h2 {{
            font-size: 1rem;
            text-transform: uppercase;
            letter-spacing: 0.05em;
            color: var(--text-secondary);
            margin-bottom: 1.5rem;
        }}
        
        .bridge-container {{
            display: flex;
            align-items: flex-end;
            justify-content: space-between;
            height: 200px;
            padding: 0 1rem;
        }}
        
        .bridge-item {{
            display: flex;
            flex-direction: column;
            align-items: center;
            flex: 1;
            max-width: 140px;
        }}
        
        .bridge-bar {{
            width: 60px;
            border-radius: 4px 4px 0 0;
            position: relative;
            transition: all 0.3s ease;
        }}
        
        .bridge-bar:hover {{ transform: scaleY(1.02); filter: brightness(1.1); }}
        
        .bridge-bar.start {{ background: var(--indigo-top); }}
        .bridge-bar.churned {{ background: var(--red-churned); }}
        .bridge-bar.declining {{ background: var(--orange-declining); }}
        .bridge-bar.growing {{ background: var(--green-growing); }}
        .bridge-bar.new {{ background: var(--teal-new); }}
        .bridge-bar.end {{ background: linear-gradient(180deg, var(--indigo-top) 0%, #818CF8 100%); }}
        
        .bridge-label {{
            margin-top: 0.75rem;
            font-size: 0.7rem;
            text-transform: uppercase;
            letter-spacing: 0.05em;
            color: var(--text-secondary);
            text-align: center;
        }}
        
        .bridge-value {{
            margin-top: 0.25rem;
            font-size: 0.8rem;
            font-weight: 600;
            font-family: 'JetBrains Mono', monospace;
        }}
        
        .bridge-connector {{
            flex: 0.3;
            display: flex;
            align-items: center;
            justify-content: center;
            color: var(--text-muted);
            font-size: 1.25rem;
        }}
        
        .narrative {{
            background: linear-gradient(135deg, var(--bg-card) 0%, {health_gradient} 100%);
            border-radius: 12px;
            padding: 1.5rem;
            margin-bottom: 2.5rem;
            border: 1px solid var(--border);
            border-left: 4px solid {health_border};
        }}
        
        .narrative h3 {{
            font-size: 0.75rem;
            text-transform: uppercase;
            letter-spacing: 0.1em;
            color: {health_border};
            margin-bottom: 0.75rem;
        }}
        
        .narrative p {{ color: var(--text-secondary); font-size: 0.95rem; line-height: 1.7; }}
        .narrative strong {{ color: var(--text-primary); }}
        
        .cohort-grid {{
            display: grid;
            grid-template-columns: repeat(2, 1fr);
            gap: 1.5rem;
            margin-bottom: 2.5rem;
        }}
        
        .cohort-card {{
            background: var(--bg-card);
            border-radius: 12px;
            border: 1px solid var(--border);
            overflow: hidden;
        }}
        
        .cohort-header {{
            padding: 1.25rem;
            display: flex;
            justify-content: space-between;
            align-items: center;
        }}
        
        .cohort-header.churned {{ background: var(--red-churned-bg); border-bottom: 2px solid var(--red-churned); }}
        .cohort-header.declining {{ background: var(--orange-declining-bg); border-bottom: 2px solid var(--orange-declining); }}
        .cohort-header.growing {{ background: var(--green-growing-bg); border-bottom: 2px solid var(--green-growing); }}
        .cohort-header.new {{ background: var(--teal-new-bg); border-bottom: 2px solid var(--teal-new); }}
        
        .cohort-title {{
            font-size: 0.75rem;
            text-transform: uppercase;
            letter-spacing: 0.05em;
            font-weight: 600;
        }}
        
        .cohort-header.churned .cohort-title {{ color: var(--red-churned); }}
        .cohort-header.declining .cohort-title {{ color: var(--orange-declining); }}
        .cohort-header.growing .cohort-title {{ color: var(--green-growing); }}
        .cohort-header.new .cohort-title {{ color: var(--teal-new); }}
        
        .cohort-count {{ font-size: 0.7rem; color: var(--text-secondary); margin-top: 0.25rem; }}
        
        .cohort-total {{
            font-family: 'JetBrains Mono', monospace;
            font-size: 1rem;
            font-weight: 600;
        }}
        
        .cohort-table {{
            width: 100%;
            border-collapse: collapse;
        }}
        
        .cohort-table th {{
            text-align: left;
            padding: 0.75rem 1rem;
            font-size: 0.65rem;
            text-transform: uppercase;
            letter-spacing: 0.05em;
            color: var(--text-muted);
            border-bottom: 1px solid var(--border);
            font-weight: 500;
        }}
        
        .cohort-table th:last-child {{ text-align: right; }}
        
        .cohort-table td {{
            padding: 0.6rem 1rem;
            font-size: 0.8rem;
            border-bottom: 1px solid var(--border);
        }}
        
        .cohort-table td:last-child {{
            text-align: right;
            font-family: 'JetBrains Mono', monospace;
            font-size: 0.75rem;
        }}
        
        .cohort-table tr:hover {{ background: var(--bg-card-hover); }}
        
        .customer-name {{ color: var(--text-primary); font-weight: 500; }}
        
        .top-section {{
            background: var(--bg-card);
            border-radius: 16px;
            border: 1px solid var(--border);
            overflow: hidden;
            margin-bottom: 2.5rem;
        }}
        
        .top-header {{
            padding: 1.25rem;
            background: var(--indigo-top-bg);
            border-bottom: 2px solid var(--indigo-top);
            display: flex;
            justify-content: space-between;
            align-items: center;
        }}
        
        .top-header h3 {{
            font-size: 0.75rem;
            text-transform: uppercase;
            letter-spacing: 0.05em;
            color: var(--indigo-top);
            font-weight: 600;
        }}
        
        .concentration-badge {{
            background: var(--indigo-top);
            color: white;
            padding: 0.4rem 1rem;
            border-radius: 20px;
            font-size: 0.8rem;
            font-weight: 600;
        }}
        
        .concentration-warning {{
            display: flex;
            align-items: center;
            gap: 0.5rem;
            padding: 0.75rem 1rem;
            background: rgba(251, 191, 36, 0.1);
            border-bottom: 1px solid var(--border);
            font-size: 0.8rem;
            color: #FBBF24;
        }}
        
        .top-table {{ width: 100%; border-collapse: collapse; }}
        
        .top-table th {{
            text-align: left;
            padding: 0.75rem 1rem;
            font-size: 0.65rem;
            text-transform: uppercase;
            letter-spacing: 0.05em;
            color: var(--text-muted);
            border-bottom: 1px solid var(--border);
            font-weight: 500;
        }}
        
        .top-table td {{
            padding: 0.6rem 1rem;
            font-size: 0.8rem;
            border-bottom: 1px solid var(--border);
        }}
        
        .top-table tr:hover {{ background: var(--bg-card-hover); }}
        
        .rank-cell {{
            font-weight: 600;
            color: var(--text-muted);
            width: 40px;
        }}
        
        .footer {{
            text-align: center;
            padding-top: 1.5rem;
            border-top: 1px solid var(--border);
            color: var(--text-muted);
            font-size: 0.75rem;
        }}
        
        @media (max-width: 1024px) {{
            .summary-strip {{ grid-template-columns: repeat(2, 1fr); }}
            .cohort-grid {{ grid-template-columns: 1fr; }}
        }}
        
        @media (max-width: 640px) {{
            .summary-strip {{ grid-template-columns: 1fr; }}
            .bridge-container {{ flex-wrap: wrap; height: auto; gap: 1rem; }}
            .bridge-connector {{ display: none; }}
        }}
    </style>
</head>
<body>
    <div class="dashboard">
        <header class="header">
            <div class="header-left">
                <h1>HYAB Sales Intelligence</h1>
                <div class="period">LTM Nov-25 vs LTM Dec-24</div>
            </div>
            <div class="header-right">
                Generated: {datetime.now().strftime("%Y-%m-%d %H:%M")}<br>
                Data source: Sales Master File
            </div>
        </header>
        
        <div class="summary-strip">
            <div class="summary-card highlight">
                <div class="label">Total LTM Revenue</div>
                <div class="value">{fmt(analysis['total_now'])} SEK</div>
                <div class="subvalue">{fmt_full(analysis['total_now'])} SEK</div>
            </div>
            <div class="summary-card">
                <div class="label">Year-over-Year</div>
                <div class="value {'positive' if analysis['pct_change'] >= 0 else 'negative'}">{'+' if analysis['pct_change'] >= 0 else ''}{analysis['pct_change']:.1f}%</div>
                <div class="subvalue">{'+' if analysis['total_change'] >= 0 else ''}{fmt(analysis['total_change'])} SEK</div>
            </div>
            <div class="summary-card">
                <div class="label">Active Customers</div>
                <div class="value">{len(analysis['active'])}</div>
                <div class="subvalue">{len(analysis['churned'])} churned · {len(analysis['new_customers'])} new</div>
            </div>
            <div class="summary-card">
                <div class="label">Movement</div>
                <div class="value">{len(analysis['growing'])} ↑ / {len(analysis['declining'])} ↓</div>
                <div class="subvalue">Growing vs declining</div>
            </div>
        </div>
        
        <div class="revenue-bridge">
            <h2>Revenue Bridge</h2>
            <div class="bridge-container">
                <div class="bridge-item">
                    <div class="bridge-bar start" style="height: {analysis['total_prev'] * scale:.0f}px;"></div>
                    <div class="bridge-label">Prior Year</div>
                    <div class="bridge-value">{fmt(analysis['total_prev'])}</div>
                </div>
                <div class="bridge-connector">→</div>
                <div class="bridge-item">
                    <div class="bridge-bar churned" style="height: {analysis['churn_revenue'] * scale:.0f}px;"></div>
                    <div class="bridge-label">Churn Loss</div>
                    <div class="bridge-value negative">-{fmt(analysis['churn_revenue'])}</div>
                </div>
                <div class="bridge-item">
                    <div class="bridge-bar declining" style="height: {analysis['decline_revenue'] * scale:.0f}px;"></div>
                    <div class="bridge-label">Decline Loss</div>
                    <div class="bridge-value negative">-{fmt(analysis['decline_revenue'])}</div>
                </div>
                <div class="bridge-connector">+</div>
                <div class="bridge-item">
                    <div class="bridge-bar growing" style="height: {analysis['growth_revenue'] * scale:.0f}px;"></div>
                    <div class="bridge-label">Growth Gain</div>
                    <div class="bridge-value positive">+{fmt(analysis['growth_revenue'])}</div>
                </div>
                <div class="bridge-item">
                    <div class="bridge-bar new" style="height: {analysis['new_revenue'] * scale:.0f}px;"></div>
                    <div class="bridge-label">New Customers</div>
                    <div class="bridge-value positive">+{fmt(analysis['new_revenue'])}</div>
                </div>
                <div class="bridge-connector">=</div>
                <div class="bridge-item">
                    <div class="bridge-bar end" style="height: {analysis['total_now'] * scale:.0f}px;"></div>
                    <div class="bridge-label">Current Year</div>
                    <div class="bridge-value">{fmt(analysis['total_now'])}</div>
                </div>
            </div>
        </div>
        
        <div class="narrative">
            <h3>Executive Summary</h3>
            <p>
                {health_text}. Total LTM revenue stands at <strong>{fmt(analysis['total_now'])} SEK</strong>, 
                representing a <strong>{'+' if analysis['pct_change'] >= 0 else ''}{analysis['pct_change']:.1f}%</strong> change year-over-year.
                The customer base includes <strong>{len(analysis['active'])}</strong> active accounts, with 
                <strong>{len(analysis['churned'])}</strong> churned ({fmt(analysis['churn_revenue'])} lost) and 
                <strong>{len(analysis['new_customers'])}</strong> new customers ({fmt(analysis['new_revenue'])} gained).
                Customer concentration shows <strong>{analysis['top10_pct']:.0f}%</strong> of revenue from top 10 accounts.
            </p>
        </div>
        
        <div class="cohort-grid">
            <div class="cohort-card">
                <div class="cohort-header churned">
                    <div>
                        <div class="cohort-title">Churned Customers</div>
                        <div class="cohort-count">{len(analysis['churned'])} accounts lost</div>
                    </div>
                    <div class="cohort-total negative">-{fmt(analysis['churn_revenue'])} SEK</div>
                </div>
                <table class="cohort-table">
                    <thead>
                        <tr>
                            <th>Customer</th>
                            <th>Was (LTM)</th>
                            <th>Lost</th>
                        </tr>
                    </thead>
                    <tbody>
                        {churned_rows}
                    </tbody>
                </table>
                {f'<div style="padding: 0.75rem 1rem; color: var(--text-muted); font-size: 0.75rem; border-top: 1px solid var(--border);">+{churned_more} more churned accounts...</div>' if churned_more > 0 else ''}
            </div>
            
            <div class="cohort-card">
                <div class="cohort-header declining">
                    <div>
                        <div class="cohort-title">Declining Customers</div>
                        <div class="cohort-count">{len(analysis['declining'])} accounts at risk</div>
                    </div>
                    <div class="cohort-total negative">-{fmt(analysis['decline_revenue'])} SEK</div>
                </div>
                <table class="cohort-table">
                    <thead>
                        <tr>
                            <th>Customer</th>
                            <th>Now</th>
                            <th>Was</th>
                            <th>Change</th>
                        </tr>
                    </thead>
                    <tbody>
                        {declining_rows}
                    </tbody>
                </table>
                {f'<div style="padding: 0.75rem 1rem; color: var(--text-muted); font-size: 0.75rem; border-top: 1px solid var(--border);">+{declining_more} more declining accounts...</div>' if declining_more > 0 else ''}
            </div>
            
            <div class="cohort-card">
                <div class="cohort-header growing">
                    <div>
                        <div class="cohort-title">Growing Customers</div>
                        <div class="cohort-count">{len(analysis['growing'])} accounts expanding</div>
                    </div>
                    <div class="cohort-total positive">+{fmt(analysis['growth_revenue'])} SEK</div>
                </div>
                <table class="cohort-table">
                    <thead>
                        <tr>
                            <th>Customer</th>
                            <th>Now</th>
                            <th>Was</th>
                            <th>Growth</th>
                        </tr>
                    </thead>
                    <tbody>
                        {growing_rows}
                    </tbody>
                </table>
                {f'<div style="padding: 0.75rem 1rem; color: var(--text-muted); font-size: 0.75rem; border-top: 1px solid var(--border);">+{growing_more} more growing accounts...</div>' if growing_more > 0 else ''}
            </div>
            
            <div class="cohort-card">
                <div class="cohort-header new">
                    <div>
                        <div class="cohort-title">New Customers</div>
                        <div class="cohort-count">{len(analysis['new_customers'])} new accounts</div>
                    </div>
                    <div class="cohort-total positive">+{fmt(analysis['new_revenue'])} SEK</div>
                </div>
                <table class="cohort-table">
                    <thead>
                        <tr>
                            <th>Customer</th>
                            <th>Revenue (LTM)</th>
                        </tr>
                    </thead>
                    <tbody>
                        {new_rows}
                    </tbody>
                </table>
                {f'<div style="padding: 0.75rem 1rem; color: var(--text-muted); font-size: 0.75rem; border-top: 1px solid var(--border);">+{new_more} more new accounts...</div>' if new_more > 0 else ''}
            </div>
        </div>
        
        <div class="top-section">
            <div class="top-header">
                <h3>Top 20 Customers</h3>
                <span class="concentration-badge">{analysis['top20_pct']:.1f}% of Revenue</span>
            </div>
            <div class="concentration-warning">
                <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2">
                    <path d="M10.29 3.86L1.82 18a2 2 0 0 0 1.71 3h16.94a2 2 0 0 0 1.71-3L13.71 3.86a2 2 0 0 0-3.42 0z"></path>
                    <line x1="12" y1="9" x2="12" y2="13"></line>
                    <line x1="12" y1="17" x2="12.01" y2="17"></line>
                </svg>
                Concentration risk: Top 20 accounts represent nearly half of total revenue
            </div>
            <table class="top-table">
                <thead>
                    <tr>
                        <th>#</th>
                        <th>Customer</th>
                        <th>LTM Revenue</th>
                        <th>YoY Change</th>
                        <th>% of Total</th>
                    </tr>
                </thead>
                <tbody>
                    {top20_rows}
                </tbody>
            </table>
            <div style="padding: 0.75rem 1rem; color: var(--text-muted); font-size: 0.75rem; border-top: 1px solid var(--border);">
                Showing top 10 of 20. Full list available in Excel export.
            </div>
        </div>
        
        <footer class="footer">
            <p>HYAB Sales Intelligence Dashboard · Generated by HYAB Data App · {datetime.now().strftime("%Y-%m-%d")}</p>
        </footer>
    </div>
</body>
</html>'''
    
    return html


def create_orderbook_dashboard(orders, wow_data=None):
    """Generate HTML dashboard for Order Book data."""
    
    def fmt(n):
        if abs(n) >= 1_000_000:
            return f"{n/1_000_000:.1f}M"
        elif abs(n) >= 1_000:
            return f"{n/1_000:.0f}k"
        else:
            return f"{n:.0f}"
    
    def fmt_full(n):
        return f"{n:,.0f}"
    
    total_sek = sum(o['belopp_sek'] for o in orders)
    
    # Analyze orders
    aging = analyze_order_aging(orders)
    large = analyze_large_orders(orders)
    top_5, top_3_pct, _ = analyze_customer_concentration(orders)
    
    # Group by customer
    by_customer = defaultdict(lambda: {'amount': 0, 'count': 0})
    for o in orders:
        by_customer[o['kund']]['amount'] += o['belopp_sek']
        by_customer[o['kund']]['count'] += 1
    
    top_customers = sorted(by_customer.items(), key=lambda x: x[1]['amount'], reverse=True)[:10]
    
    # Generate top customers rows
    top_rows = ""
    for i, (name, data) in enumerate(top_customers, 1):
        pct = (data['amount'] / total_sek * 100) if total_sek > 0 else 0
        top_rows += f'''
        <tr>
            <td class="rank-cell">{i}</td>
            <td>{name[:40]}</td>
            <td>{fmt_full(data['amount'])}</td>
            <td>{data['count']}</td>
            <td>{pct:.1f}%</td>
        </tr>'''
    
    # Generate aging rows
    aging_rows = ""
    for o in aging[:7]:
        aging_rows += f'''
        <tr>
            <td class="customer-name">{o['kund'][:30]}</td>
            <td>{o['ordernr']}</td>
            <td>{fmt_full(o['belopp_sek'])}</td>
            <td class="negative">{o.get('age_days', 90)}+ days</td>
        </tr>'''
    
    # Generate large order rows
    large_rows = ""
    for o in large[:7]:
        large_rows += f'''
        <tr>
            <td class="customer-name">{o['kund'][:30]}</td>
            <td>{o['ordernr']}</td>
            <td class="positive">{fmt_full(o['belopp_sek'])}</td>
        </tr>'''
    
    # WoW comparison
    wow_section = ""
    if wow_data:
        wow_color = "positive" if wow_data['net_amount'] >= 0 else "negative"
        wow_sign = "+" if wow_data['net_amount'] >= 0 else ""
        wow_section = f'''
        <div class="summary-card">
            <div class="label">vs Last Week</div>
            <div class="value {wow_color}">{wow_sign}{fmt(wow_data['net_amount'])}</div>
            <div class="subvalue">{wow_sign}{wow_data['net_count']} orders</div>
        </div>'''
    else:
        wow_section = '''
        <div class="summary-card">
            <div class="label">vs Last Week</div>
            <div class="value">—</div>
            <div class="subvalue">No comparison data</div>
        </div>'''
    
    # Health assessment
    issues = []
    if aging:
        issues.append(f"{len(aging)} aging orders")
    if top_3_pct > 50:
        issues.append(f"high concentration ({top_3_pct:.0f}%)")
    
    if not issues:
        health_text = "Order book is healthy with no major concerns"
        health_gradient = "rgba(22, 163, 74, 0.05)"
        health_border = "#16A34A"
    elif len(issues) == 1:
        health_text = f"Order book has one concern: {issues[0]}"
        health_gradient = "rgba(249, 115, 22, 0.05)"
        health_border = "#F97316"
    else:
        health_text = f"Order book needs attention: {', '.join(issues)}"
        health_gradient = "rgba(220, 38, 38, 0.05)"
        health_border = "#DC2626"
    
    html = f'''<!DOCTYPE html>
<html lang="en">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>HYAB Order Book Dashboard</title>
    <link href="https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700&family=JetBrains+Mono:wght@500&display=swap" rel="stylesheet">
    <style>
        :root {{
            --bg-primary: #0F172A; --bg-card: #1E293B; --bg-card-hover: #334155;
            --text-primary: #F8FAFC; --text-secondary: #94A3B8; --text-muted: #64748B;
            --border: #334155; --positive: #22C55E; --negative: #EF4444;
            --indigo-top: #6366F1; --indigo-top-bg: rgba(99, 102, 241, 0.15);
            --orange-warning: #F97316; --orange-warning-bg: rgba(249, 115, 22, 0.15);
        }}
        * {{ margin: 0; padding: 0; box-sizing: border-box; }}
        body {{ font-family: 'Inter', sans-serif; background: var(--bg-primary); color: var(--text-primary); line-height: 1.5; min-height: 100vh; }}
        .dashboard {{ max-width: 1400px; margin: 0 auto; padding: 2rem; }}
        .header {{ display: flex; justify-content: space-between; align-items: flex-start; margin-bottom: 2rem; padding-bottom: 1.5rem; border-bottom: 1px solid var(--border); }}
        .header-left h1 {{ font-size: 1.75rem; font-weight: 700; }}
        .header-left .period {{ color: var(--text-secondary); font-size: 0.9rem; }}
        .header-right {{ text-align: right; color: var(--text-muted); font-size: 0.8rem; }}
        .summary-strip {{ display: grid; grid-template-columns: repeat(4, 1fr); gap: 1rem; margin-bottom: 2.5rem; }}
        .summary-card {{ background: var(--bg-card); border-radius: 12px; padding: 1.25rem; border: 1px solid var(--border); }}
        .summary-card .label {{ font-size: 0.75rem; text-transform: uppercase; letter-spacing: 0.05em; color: var(--text-secondary); margin-bottom: 0.5rem; }}
        .summary-card .value {{ font-size: 1.5rem; font-weight: 700; font-family: 'JetBrains Mono', monospace; }}
        .summary-card .subvalue {{ font-size: 0.85rem; color: var(--text-secondary); margin-top: 0.25rem; }}
        .summary-card.highlight {{ background: linear-gradient(135deg, var(--bg-card) 0%, rgba(99, 102, 241, 0.1) 100%); border-color: var(--indigo-top); }}
        .positive {{ color: var(--positive); }} .negative {{ color: var(--negative); }}
        .narrative {{ background: linear-gradient(135deg, var(--bg-card) 0%, {health_gradient} 100%); border-radius: 12px; padding: 1.5rem; margin-bottom: 2.5rem; border: 1px solid var(--border); border-left: 4px solid {health_border}; }}
        .narrative h3 {{ font-size: 0.75rem; text-transform: uppercase; letter-spacing: 0.1em; color: {health_border}; margin-bottom: 0.75rem; }}
        .narrative p {{ color: var(--text-secondary); font-size: 0.95rem; line-height: 1.7; }}
        .narrative strong {{ color: var(--text-primary); }}
        .grid-2 {{ display: grid; grid-template-columns: repeat(2, 1fr); gap: 1.5rem; margin-bottom: 2.5rem; }}
        .card {{ background: var(--bg-card); border-radius: 12px; border: 1px solid var(--border); overflow: hidden; }}
        .card-header {{ padding: 1.25rem; display: flex; justify-content: space-between; align-items: center; }}
        .card-header.warning {{ background: var(--orange-warning-bg); border-bottom: 2px solid var(--orange-warning); }}
        .card-header.warning .title {{ color: var(--orange-warning); }}
        .card-header.top {{ background: var(--indigo-top-bg); border-bottom: 2px solid var(--indigo-top); }}
        .card-header.top .title {{ color: var(--indigo-top); }}
        .title {{ font-size: 0.75rem; text-transform: uppercase; letter-spacing: 0.05em; font-weight: 600; }}
        .count {{ font-size: 0.7rem; color: var(--text-secondary); margin-top: 0.25rem; }}
        .total {{ font-family: 'JetBrains Mono', monospace; font-size: 1rem; font-weight: 600; }}
        table {{ width: 100%; border-collapse: collapse; }}
        th {{ text-align: left; padding: 0.75rem 1rem; font-size: 0.65rem; text-transform: uppercase; letter-spacing: 0.05em; color: var(--text-muted); border-bottom: 1px solid var(--border); font-weight: 500; }}
        th:last-child {{ text-align: right; }}
        td {{ padding: 0.6rem 1rem; font-size: 0.8rem; border-bottom: 1px solid var(--border); }}
        td:last-child {{ text-align: right; font-family: 'JetBrains Mono', monospace; font-size: 0.75rem; }}
        tr:hover {{ background: var(--bg-card-hover); }}
        .customer-name {{ color: var(--text-primary); font-weight: 500; }}
        .rank-cell {{ font-weight: 600; color: var(--text-muted); width: 40px; }}
        .footer {{ text-align: center; padding-top: 1.5rem; border-top: 1px solid var(--border); color: var(--text-muted); font-size: 0.75rem; }}
        @media (max-width: 1024px) {{ .summary-strip {{ grid-template-columns: repeat(2, 1fr); }} .grid-2 {{ grid-template-columns: 1fr; }} }}
    </style>
</head>
<body>
    <div class="dashboard">
        <header class="header">
            <div class="header-left">
                <h1>HYAB Order Book</h1>
                <div class="period">Weekly Snapshot</div>
            </div>
            <div class="header-right">Generated: {datetime.now().strftime("%Y-%m-%d %H:%M")}</div>
        </header>
        
        <div class="summary-strip">
            <div class="summary-card highlight">
                <div class="label">Total Orders</div>
                <div class="value">{len(orders)}</div>
                <div class="subvalue">{len(by_customer)} customers</div>
            </div>
            <div class="summary-card">
                <div class="label">Order Value</div>
                <div class="value">{fmt(total_sek)} SEK</div>
                <div class="subvalue">{fmt_full(total_sek)} SEK</div>
            </div>
            {wow_section}
            <div class="summary-card">
                <div class="label">Concentration</div>
                <div class="value {'negative' if top_3_pct > 50 else ''}">{top_3_pct:.0f}%</div>
                <div class="subvalue">Top 3 customers</div>
            </div>
        </div>
        
        <div class="narrative">
            <h3>Summary</h3>
            <p>{health_text}. Total order book stands at <strong>{fmt(total_sek)} SEK</strong> across <strong>{len(orders)}</strong> orders from <strong>{len(by_customer)}</strong> customers. {"There are <strong>" + str(len(aging)) + "</strong> orders older than 3 months requiring attention." if aging else "All orders are current."}</p>
        </div>
        
        <div class="grid-2">
            <div class="card">
                <div class="card-header warning">
                    <div>
                        <div class="title">Aging Orders</div>
                        <div class="count">{len(aging)} orders > 3 months</div>
                    </div>
                    <div class="total negative">{fmt(sum(o['belopp_sek'] for o in aging))} SEK</div>
                </div>
                <table>
                    <thead><tr><th>Customer</th><th>Order</th><th>Amount</th><th>Age</th></tr></thead>
                    <tbody>{aging_rows if aging_rows else '<tr><td colspan="4" style="text-align:center;color:var(--positive)">✓ No aging orders</td></tr>'}</tbody>
                </table>
            </div>
            
            <div class="card">
                <div class="card-header top">
                    <div>
                        <div class="title">Large Orders</div>
                        <div class="count">{len(large)} orders > 100k</div>
                    </div>
                    <div class="total positive">{fmt(sum(o['belopp_sek'] for o in large))} SEK</div>
                </div>
                <table>
                    <thead><tr><th>Customer</th><th>Order</th><th>Amount</th></tr></thead>
                    <tbody>{large_rows if large_rows else '<tr><td colspan="3" style="text-align:center;color:var(--text-muted)">No orders > 100k</td></tr>'}</tbody>
                </table>
            </div>
        </div>
        
        <div class="card" style="margin-bottom: 2.5rem;">
            <div class="card-header top">
                <div>
                    <div class="title">Top 10 Customers</div>
                    <div class="count">By order value</div>
                </div>
                <div class="total">{fmt(sum(c[1]['amount'] for c in top_customers))} SEK</div>
            </div>
            <table>
                <thead><tr><th>#</th><th>Customer</th><th>Amount</th><th>Orders</th><th>% of Total</th></tr></thead>
                <tbody>{top_rows}</tbody>
            </table>
        </div>
        
        <footer class="footer">
            <p>HYAB Order Book Dashboard · Generated by HYAB Data App · {datetime.now().strftime("%Y-%m-%d")}</p>
        </footer>
    </div>
</body>
</html>'''
    
    return html


def create_sales_dashboard(sales, stats):
    """Generate HTML dashboard for Sales data."""
    
    def fmt(n):
        if abs(n) >= 1_000_000:
            return f"{n/1_000_000:.1f}M"
        elif abs(n) >= 1_000:
            return f"{n/1_000:.0f}k"
        else:
            return f"{n:.0f}"
    
    def fmt_full(n):
        return f"{n:,.0f}"
    
    total = stats['total']
    
    # Top articles by value
    top_articles = sorted(sales, key=lambda x: x['summa'], reverse=True)[:10]
    
    # Generate top articles rows
    articles_rows = ""
    for i, a in enumerate(top_articles, 1):
        pct = (a['summa'] / total * 100) if total > 0 else 0
        articles_rows += f'''
        <tr>
            <td class="rank-cell">{i}</td>
            <td>{a['artikelnr']}</td>
            <td>{(a['artikelnamn'] or '')[:35]}</td>
            <td>{fmt_full(a['summa'])}</td>
            <td>{pct:.1f}%</td>
        </tr>'''
    
    # New articles section
    new_articles = stats.get('new_articles', [])
    new_rows = ""
    if new_articles:
        for a in new_articles[:7]:
            new_rows += f'''
            <tr>
                <td>{a['artikelnr']}</td>
                <td>{(a['artikelnamn'] or '')[:35]}</td>
                <td class="positive">{fmt_full(a['summa'])}</td>
            </tr>'''
    
    # Health text
    if new_articles:
        health_text = f"Sales data processed with {len(new_articles)} new articles requiring addition to master file"
        health_gradient = "rgba(249, 115, 22, 0.05)"
        health_border = "#F97316"
    else:
        health_text = "Sales data processed successfully with all articles matched to master file"
        health_gradient = "rgba(22, 163, 74, 0.05)"
        health_border = "#16A34A"
    
    html = f'''<!DOCTYPE html>
<html lang="en">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>HYAB Sales Dashboard</title>
    <link href="https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700&family=JetBrains+Mono:wght@500&display=swap" rel="stylesheet">
    <style>
        :root {{
            --bg-primary: #0F172A; --bg-card: #1E293B; --bg-card-hover: #334155;
            --text-primary: #F8FAFC; --text-secondary: #94A3B8; --text-muted: #64748B;
            --border: #334155; --positive: #22C55E; --negative: #EF4444;
            --indigo-top: #6366F1; --indigo-top-bg: rgba(99, 102, 241, 0.15);
            --orange-warning: #F97316; --orange-warning-bg: rgba(249, 115, 22, 0.15);
        }}
        * {{ margin: 0; padding: 0; box-sizing: border-box; }}
        body {{ font-family: 'Inter', sans-serif; background: var(--bg-primary); color: var(--text-primary); line-height: 1.5; min-height: 100vh; }}
        .dashboard {{ max-width: 1400px; margin: 0 auto; padding: 2rem; }}
        .header {{ display: flex; justify-content: space-between; align-items: flex-start; margin-bottom: 2rem; padding-bottom: 1.5rem; border-bottom: 1px solid var(--border); }}
        .header-left h1 {{ font-size: 1.75rem; font-weight: 700; }}
        .header-left .period {{ color: var(--text-secondary); font-size: 0.9rem; }}
        .header-right {{ text-align: right; color: var(--text-muted); font-size: 0.8rem; }}
        .summary-strip {{ display: grid; grid-template-columns: repeat(3, 1fr); gap: 1rem; margin-bottom: 2.5rem; }}
        .summary-card {{ background: var(--bg-card); border-radius: 12px; padding: 1.25rem; border: 1px solid var(--border); }}
        .summary-card .label {{ font-size: 0.75rem; text-transform: uppercase; letter-spacing: 0.05em; color: var(--text-secondary); margin-bottom: 0.5rem; }}
        .summary-card .value {{ font-size: 1.5rem; font-weight: 700; font-family: 'JetBrains Mono', monospace; }}
        .summary-card .subvalue {{ font-size: 0.85rem; color: var(--text-secondary); margin-top: 0.25rem; }}
        .summary-card.highlight {{ background: linear-gradient(135deg, var(--bg-card) 0%, rgba(99, 102, 241, 0.1) 100%); border-color: var(--indigo-top); }}
        .positive {{ color: var(--positive); }} .negative {{ color: var(--negative); }}
        .narrative {{ background: linear-gradient(135deg, var(--bg-card) 0%, {health_gradient} 100%); border-radius: 12px; padding: 1.5rem; margin-bottom: 2.5rem; border: 1px solid var(--border); border-left: 4px solid {health_border}; }}
        .narrative h3 {{ font-size: 0.75rem; text-transform: uppercase; letter-spacing: 0.1em; color: {health_border}; margin-bottom: 0.75rem; }}
        .narrative p {{ color: var(--text-secondary); font-size: 0.95rem; line-height: 1.7; }}
        .narrative strong {{ color: var(--text-primary); }}
        .grid-2 {{ display: grid; grid-template-columns: 2fr 1fr; gap: 1.5rem; margin-bottom: 2.5rem; }}
        .card {{ background: var(--bg-card); border-radius: 12px; border: 1px solid var(--border); overflow: hidden; }}
        .card-header {{ padding: 1.25rem; display: flex; justify-content: space-between; align-items: center; }}
        .card-header.warning {{ background: var(--orange-warning-bg); border-bottom: 2px solid var(--orange-warning); }}
        .card-header.warning .title {{ color: var(--orange-warning); }}
        .card-header.top {{ background: var(--indigo-top-bg); border-bottom: 2px solid var(--indigo-top); }}
        .card-header.top .title {{ color: var(--indigo-top); }}
        .title {{ font-size: 0.75rem; text-transform: uppercase; letter-spacing: 0.05em; font-weight: 600; }}
        .count {{ font-size: 0.7rem; color: var(--text-secondary); margin-top: 0.25rem; }}
        .total {{ font-family: 'JetBrains Mono', monospace; font-size: 1rem; font-weight: 600; }}
        table {{ width: 100%; border-collapse: collapse; }}
        th {{ text-align: left; padding: 0.75rem 1rem; font-size: 0.65rem; text-transform: uppercase; letter-spacing: 0.05em; color: var(--text-muted); border-bottom: 1px solid var(--border); font-weight: 500; }}
        th:last-child {{ text-align: right; }}
        td {{ padding: 0.6rem 1rem; font-size: 0.8rem; border-bottom: 1px solid var(--border); }}
        td:last-child {{ text-align: right; font-family: 'JetBrains Mono', monospace; font-size: 0.75rem; }}
        tr:hover {{ background: var(--bg-card-hover); }}
        .rank-cell {{ font-weight: 600; color: var(--text-muted); width: 40px; }}
        .footer {{ text-align: center; padding-top: 1.5rem; border-top: 1px solid var(--border); color: var(--text-muted); font-size: 0.75rem; }}
        @media (max-width: 1024px) {{ .summary-strip {{ grid-template-columns: 1fr; }} .grid-2 {{ grid-template-columns: 1fr; }} }}
    </style>
</head>
<body>
    <div class="dashboard">
        <header class="header">
            <div class="header-left">
                <h1>HYAB Monthly Sales</h1>
                <div class="period">Monthly Import</div>
            </div>
            <div class="header-right">Generated: {datetime.now().strftime("%Y-%m-%d %H:%M")}</div>
        </header>
        
        <div class="summary-strip">
            <div class="summary-card highlight">
                <div class="label">Total Sales</div>
                <div class="value">{fmt(total)} SEK</div>
                <div class="subvalue">{fmt_full(total)} SEK</div>
            </div>
            <div class="summary-card">
                <div class="label">Articles</div>
                <div class="value">{stats['processed']}</div>
                <div class="subvalue">Line items processed</div>
            </div>
            <div class="summary-card">
                <div class="label">New Articles</div>
                <div class="value {'negative' if new_articles else 'positive'}">{len(new_articles)}</div>
                <div class="subvalue">{'Require addition' if new_articles else 'All matched'}</div>
            </div>
        </div>
        
        <div class="narrative">
            <h3>Summary</h3>
            <p>{health_text}. Total monthly sales of <strong>{fmt(total)} SEK</strong> across <strong>{stats['processed']}</strong> line items.</p>
        </div>
        
        <div class="grid-2">
            <div class="card">
                <div class="card-header top">
                    <div>
                        <div class="title">Top 10 Articles</div>
                        <div class="count">By sales value</div>
                    </div>
                    <div class="total">{fmt(sum(a['summa'] for a in top_articles))} SEK</div>
                </div>
                <table>
                    <thead><tr><th>#</th><th>Article</th><th>Name</th><th>Amount</th><th>%</th></tr></thead>
                    <tbody>{articles_rows}</tbody>
                </table>
            </div>
            
            <div class="card">
                <div class="card-header {'warning' if new_articles else 'top'}">
                    <div>
                        <div class="title">New Articles</div>
                        <div class="count">{len(new_articles)} to add</div>
                    </div>
                    <div class="total {'negative' if new_articles else ''}">{fmt(sum(a['summa'] for a in new_articles)) if new_articles else '—'}</div>
                </div>
                <table>
                    <thead><tr><th>Article</th><th>Name</th><th>Amount</th></tr></thead>
                    <tbody>{new_rows if new_rows else '<tr><td colspan="3" style="text-align:center;color:var(--positive)">✓ All articles matched</td></tr>'}</tbody>
                </table>
            </div>
        </div>
        
        <footer class="footer">
            <p>HYAB Sales Dashboard · Generated by HYAB Data App · {datetime.now().strftime("%Y-%m-%d")}</p>
        </footer>
    </div>
</body>
</html>'''
    
    return html


# =============================================================================
# SALES PARSING (Original)
# =============================================================================

def parse_sales_data(ws_raw):
    """Parse raw sales data."""
    sales = []
    
    for row in range(2, ws_raw.max_row + 1):
        artikelnr = ws_raw.cell(row, 2).value
        if artikelnr is None:
            continue
        
        summa = clean_number(ws_raw.cell(row, 4).value)
        if summa is None or summa == 0:
            continue
        
        sales.append({
            'artikelnr': str(artikelnr).strip(),
            'artikelnamn': ws_raw.cell(row, 3).value,
            'summa': summa,
            'antal': clean_number(ws_raw.cell(row, 5).value) or 0,
        })
    
    return sales


def load_master_lists(wb_master):
    """Load article and customer lists from master file."""
    articles = set()
    customers = set()
    
    if 'Försäljning per artikel' in wb_master.sheetnames:
        ws = wb_master['Försäljning per artikel']
        for row in range(2, ws.max_row + 1):
            art = ws.cell(row, 1).value
            if art:
                articles.add(str(art).strip().lower())
    
    if 'Försäljning per kund' in wb_master.sheetnames:
        ws = wb_master['Försäljning per kund']
        for row in range(2, ws.max_row + 1):
            kund = ws.cell(row, 2).value
            if kund:
                customers.add(str(kund).strip().lower())
    
    return articles, customers


def create_sales_output(sales, master_articles=None, master_customers=None):
    """Create sales output with analytics."""
    wb = openpyxl.Workbook()
    
    total_sales = sum(s['summa'] for s in sales)
    
    # --- Sheet 1: Summary ---
    ws_summary = wb.active
    ws_summary.title = 'Summary'
    
    ws_summary['A1'] = 'HYAB MONTHLY SALES'
    ws_summary['A1'].font = TITLE_FONT
    ws_summary['A2'] = f'Generated: {datetime.now().strftime("%Y-%m-%d %H:%M")}'
    
    row = 4
    ws_summary.cell(row, 1, 'OVERVIEW')
    ws_summary.cell(row, 1).font = SUBTITLE_FONT
    row += 1
    
    ws_summary.cell(row, 1, 'Total sales:')
    ws_summary.cell(row, 2, f'{total_sales:,.0f} SEK')
    row += 1
    
    ws_summary.cell(row, 1, 'Row count:')
    ws_summary.cell(row, 2, len(sales))
    row += 2
    
    # New items to add
    new_articles = []
    
    if master_articles is not None:
        for s in sales:
            if s['artikelnr'].lower() not in master_articles:
                new_articles.append(s)
        
        if new_articles:
            ws_summary.cell(row, 1, f'🆕 {len(new_articles)} new articles to add to master')
            ws_summary.cell(row, 1).font = RED_FONT
            row += 1
    
    ws_summary.column_dimensions['A'].width = 45
    ws_summary.column_dimensions['B'].width = 25
    
    # --- Sheet 2: Raw Data ---
    ws_raw = wb.create_sheet('Raw Data')
    headers = ['', 'Article No', 'Article Name', 'Amount excl. VAT', 'Count', 'TB', 'TG']
    style_header(ws_raw, headers)
    
    row = 2
    for s in sales:
        ws_raw.cell(row, 2, s['artikelnr'])
        ws_raw.cell(row, 3, s['artikelnamn'])
        ws_raw.cell(row, 4, s['summa'])
        ws_raw.cell(row, 5, s['antal'])
        row += 1
    
    ws_raw.cell(row + 1, 3, 'TOTAL')
    ws_raw.cell(row + 1, 3).font = BOLD_FONT
    ws_raw.cell(row + 1, 4, f'=SUM(D2:D{row-1})')
    
    ws_raw.column_dimensions['B'].width = 18
    ws_raw.column_dimensions['C'].width = 40
    ws_raw.column_dimensions['D'].width = 15
    
    # --- Sheet 3: New Articles ---
    if master_articles is not None:
        ws_new = wb.create_sheet('New Articles')
        style_header(ws_new, ['Article No', 'Article Name', 'Amount', 'Action'])
        
        if new_articles:
            row = 2
            for s in new_articles:
                ws_new.cell(row, 1, s['artikelnr'])
                ws_new.cell(row, 2, s['artikelnamn'])
                ws_new.cell(row, 3, s['summa'])
                ws_new.cell(row, 4, 'ADD')
                ws_new.cell(row, 4).fill = HIGHLIGHT_FILL
                row += 1
        else:
            ws_new.cell(2, 1, '✓ No new articles')
            ws_new.cell(2, 1).font = GREEN_FONT
        
        ws_new.column_dimensions['A'].width = 18
        ws_new.column_dimensions['B'].width = 40
        ws_new.column_dimensions['C'].width = 12
        ws_new.column_dimensions['D'].width = 12
    
    stats = {
        'processed': len(sales),
        'total': total_sales,
        'new_articles': new_articles,
    }
    
    return wb, stats


# =============================================================================
# ORDER BOOK OUTPUT
# =============================================================================

def create_order_book_output(orders, fx_rates, wow_data=None):
    """Create order book output with analytics."""
    wb = openpyxl.Workbook()
    
    total_sek = sum(o['belopp_sek'] for o in orders)
    aging = analyze_order_aging(orders)
    large = analyze_large_orders(orders)
    anomalies = detect_order_anomalies(orders)
    top_5, top_3_pct, top_1_pct = analyze_customer_concentration(orders)
    
    # --- Sheet 1: Summary ---
    ws_summary = wb.active
    ws_summary.title = 'Summary'
    
    ws_summary['A1'] = 'HYAB ORDER BOOK'
    ws_summary['A1'].font = TITLE_FONT
    ws_summary['A2'] = f'Generated: {datetime.now().strftime("%Y-%m-%d %H:%M")}'
    
    row = 4
    ws_summary.cell(row, 1, 'OVERVIEW')
    ws_summary.cell(row, 1).font = SUBTITLE_FONT
    row += 1
    
    ws_summary.cell(row, 1, 'Open orders:')
    ws_summary.cell(row, 2, len(orders))
    row += 1
    
    ws_summary.cell(row, 1, 'Total value:')
    ws_summary.cell(row, 2, f'{total_sek:,.0f} SEK')
    row += 2
    
    # Week-over-week
    if wow_data:
        ws_summary.cell(row, 1, 'WEEK-OVER-WEEK')
        ws_summary.cell(row, 1).font = SUBTITLE_FONT
        row += 1
        
        ws_summary.cell(row, 1, 'New orders:')
        ws_summary.cell(row, 2, f"+{wow_data['new']['count']} ({format_sek(wow_data['new']['total'])} SEK)")
        ws_summary.cell(row, 2).font = GREEN_FONT
        row += 1
        
        ws_summary.cell(row, 1, 'Closed orders:')
        ws_summary.cell(row, 2, f"-{wow_data['closed']['count']} ({format_sek(wow_data['closed']['total'])} SEK)")
        row += 1
        
        ws_summary.cell(row, 1, 'Net change:')
        net_str = f"{wow_data['net_count']:+d} orders, {format_sek(wow_data['net_amount'])} SEK"
        ws_summary.cell(row, 2, net_str)
        ws_summary.cell(row, 2).font = GREEN_FONT if wow_data['net_amount'] >= 0 else RED_FONT
        row += 2
    
    # Alerts
    ws_summary.cell(row, 1, 'ALERTS')
    ws_summary.cell(row, 1).font = SUBTITLE_FONT
    row += 1
    
    if aging:
        ws_summary.cell(row, 1, f'⏰ {len(aging)} orders older than 3 months')
        ws_summary.cell(row, 1).font = RED_FONT
        row += 1
    
    if large:
        ws_summary.cell(row, 1, f'💰 {len(large)} orders over 100k SEK')
        row += 1
    
    if top_3_pct > 50:
        ws_summary.cell(row, 1, f'📊 Top 3 customers = {top_3_pct:.0f}% of value')
        row += 1
    
    ws_summary.column_dimensions['A'].width = 35
    ws_summary.column_dimensions['B'].width = 30
    
    # --- Sheet 2: Week-over-Week ---
    if wow_data:
        ws_wow = wb.create_sheet('Week-over-Week')
        
        row = 1
        ws_wow.cell(row, 1, 'NEW ORDERS')
        ws_wow.cell(row, 1).font = SUBTITLE_FONT
        row += 1
        
        if wow_data['new']['orders']:
            style_header(ws_wow, ['Order No', 'Customer', 'Amount SEK'], row)
            row += 1
            for o in wow_data['new']['orders'][:20]:
                ws_wow.cell(row, 1, o['ordernr'])
                ws_wow.cell(row, 2, o['kundnamn'])
                ws_wow.cell(row, 3, o['belopp_sek'])
                ws_wow.cell(row, 1).fill = SUCCESS_FILL
                row += 1
        else:
            ws_wow.cell(row, 1, 'No new orders')
            row += 1
        
        row += 1
        ws_wow.cell(row, 1, 'CLOSED ORDERS')
        ws_wow.cell(row, 1).font = SUBTITLE_FONT
        row += 1
        
        if wow_data['closed']['orders']:
            style_header(ws_wow, ['Order No', 'Customer', 'Amount SEK'], row)
            row += 1
            for o in wow_data['closed']['orders'][:20]:
                ws_wow.cell(row, 1, o['ordernr'])
                ws_wow.cell(row, 2, o['kundnamn'])
                ws_wow.cell(row, 3, o['belopp_sek'])
                row += 1
        else:
            ws_wow.cell(row, 1, 'No closed orders')
            row += 1
        
        ws_wow.column_dimensions['A'].width = 12
        ws_wow.column_dimensions['B'].width = 35
        ws_wow.column_dimensions['C'].width = 15
    
    # --- Sheet 3: Warnings ---
    ws_alerts = wb.create_sheet('Warnings')
    
    row = 1
    ws_alerts['A1'] = 'WARNINGS'
    ws_alerts['A1'].font = TITLE_FONT
    row = 3
    
    if aging:
        ws_alerts.cell(row, 1, 'AGING ORDERS (>3 months)')
        ws_alerts.cell(row, 1).font = SUBTITLE_FONT
        row += 1
        style_header(ws_alerts, ['Order No', 'Customer', 'Order Date', 'Months', 'Amount SEK'], row)
        row += 1
        for a in aging[:15]:
            ws_alerts.cell(row, 1, a['ordernr'])
            ws_alerts.cell(row, 2, a['kundnamn'])
            ws_alerts.cell(row, 3, a['orderdatum'])
            ws_alerts.cell(row, 4, f"{a['months_old']} mo")
            ws_alerts.cell(row, 5, a['belopp_sek'])
            ws_alerts.cell(row, 1).fill = ALERT_FILL
            row += 1
        row += 1
    
    if large:
        ws_alerts.cell(row, 1, 'LARGE ORDERS (>100k SEK)')
        ws_alerts.cell(row, 1).font = SUBTITLE_FONT
        row += 1
        style_header(ws_alerts, ['Order No', 'Customer', 'Amount SEK', 'Currency'], row)
        row += 1
        for o in large[:10]:
            ws_alerts.cell(row, 1, o['ordernr'])
            ws_alerts.cell(row, 2, o['kundnamn'])
            ws_alerts.cell(row, 3, o['belopp_sek'])
            ws_alerts.cell(row, 4, o['valuta'])
            ws_alerts.cell(row, 1).fill = HIGHLIGHT_FILL
            row += 1
        row += 1
    
    ws_alerts.column_dimensions['A'].width = 12
    ws_alerts.column_dimensions['B'].width = 35
    ws_alerts.column_dimensions['C'].width = 15
    ws_alerts.column_dimensions['D'].width = 12
    ws_alerts.column_dimensions['E'].width = 15
    
    # --- Sheet 4: Order Book (cleaned data) ---
    ws_data = wb.create_sheet('Order Book')
    
    headers = ['Order No', 'Order Date', 'Customer', 'Status', 'Inv.status', 
               'Amount', 'Currency', 'Amount SEK', 'Delivery Date', 'Month', 
               'Count art.', 'Risk', 'Risk amount', 'Comment']
    style_header(ws_data, headers)
    
    for col in [9, 11, 12, 13, 14]:
        ws_data.cell(1, col).fill = HIGHLIGHT_FILL
    
    row = 2
    for o in orders:
        ws_data.cell(row, 1, o['ordernr'])
        ws_data.cell(row, 2, o['orderdatum'])
        ws_data.cell(row, 3, o['kundnamn'])
        ws_data.cell(row, 4, o['status'])
        ws_data.cell(row, 5, o['fakt_status'])
        ws_data.cell(row, 6, o['belopp'])
        ws_data.cell(row, 7, o['valuta'])
        ws_data.cell(row, 8, o['belopp_sek'])
        ws_data.cell(row, 10, f'=IF(I{row}="","",DATE(YEAR(I{row}),MONTH(I{row}),1))')
        
        if 'partial inv' in str(o['fakt_status']).lower():
            for col in range(1, 15):
                ws_data.cell(row, col).fill = HIGHLIGHT_FILL
        
        row += 1
    
    row += 1
    ws_data.cell(row, 1, 'TOTAL')
    ws_data.cell(row, 1).font = BOLD_FONT
    ws_data.cell(row, 8, f'=SUM(H2:H{row-2})')
    ws_data.cell(row, 8).font = BOLD_FONT
    
    row += 2
    ws_data.cell(row, 1, 'Exchange Rates:')
    ws_data.cell(row, 1).font = BOLD_FONT
    for curr, rate in fx_rates.items():
        if curr != 'SEK':
            row += 1
            ws_data.cell(row, 1, f'{curr}:')
            ws_data.cell(row, 2, rate)
    
    widths = {'A': 10, 'B': 12, 'C': 30, 'D': 10, 'E': 12, 'F': 10, 'G': 8, 
              'H': 12, 'I': 14, 'J': 12, 'K': 10, 'L': 8, 'M': 12, 'N': 20}
    for col, width in widths.items():
        ws_data.column_dimensions[col].width = width
    
    return wb


# =============================================================================
# MAIN APP
# =============================================================================

_page_title("Clean your data")

# Mode selector
_section_label("Mode")
mode = st.radio("Mode", ["Order Book", "Sales", "Intelligence"], label_visibility="collapsed")

st.markdown("<div style='height: 16px'></div>", unsafe_allow_html=True)


# =============================================================================
# ORDER BOOK MODE
# =============================================================================

if mode == "Order Book":
    # FX rates
    _section_label("Exchange rates")
    col1, col2, col3 = st.columns(3)
    with col1:
        eur_rate = st.number_input("EUR", value=DEFAULT_FX_RATES['EUR'], step=0.01, format="%.2f")
    with col2:
        usd_rate = st.number_input("USD", value=DEFAULT_FX_RATES['USD'], step=0.01, format="%.2f")
    with col3:
        gbp_rate = st.number_input("GBP", value=DEFAULT_FX_RATES['GBP'], step=0.01, format="%.2f")
    
    fx_rates = {'SEK': 1.0, 'EUR': eur_rate, 'USD': usd_rate, 'GBP': gbp_rate}
    
    st.markdown("<div style='height: 16px'></div>", unsafe_allow_html=True)
    
    # File uploads
    _section_label("Files")
    col1, col2 = st.columns(2)
    with col1:
        current_file = st.file_uploader("This week", type=['xlsx'], key="ob_current")
    with col2:
        previous_file = st.file_uploader("Last week (optional)", type=['xlsx'], key="ob_previous")
    
    st.markdown("<div style='height: 8px'></div>", unsafe_allow_html=True)
    
    if st.button("Process", type="primary", disabled=not current_file, use_container_width=True):
        if current_file:
            try:
                wb_current = openpyxl.load_workbook(current_file)
                
                if 'Order book' not in wb_current.sheetnames:
                    st.error("Could not find 'Order book' sheet")
                else:
                    with st.spinner("Processing..."):
                        current_orders = parse_order_book(wb_current['Order book'], fx_rates)
                        
                        wow_data = None
                        if previous_file:
                            try:
                                wb_prev = openpyxl.load_workbook(previous_file)
                                if 'Order book' in wb_prev.sheetnames:
                                    previous_orders = parse_order_book(wb_prev['Order book'], fx_rates)
                                    wow_data = analyze_week_over_week(current_orders, previous_orders)
                            except Exception:
                                pass
                        
                        wb_out = create_order_book_output(current_orders, fx_rates, wow_data)
                        
                        # Generate dashboard
                        dashboard_html = create_orderbook_dashboard(current_orders, wow_data)
                    
                    st.session_state['ob_results'] = {
                        'orders': current_orders,
                        'wow_data': wow_data,
                        'workbook': to_excel_bytes(wb_out),
                        'dashboard': dashboard_html,
                    }
                    st.rerun()
            
            except Exception as e:
                st.error(f"Error: {str(e)}")
    
    if 'ob_results' in st.session_state:
        results = st.session_state['ob_results']
        orders = results['orders']
        wow_data = results['wow_data']
        
        _success_banner()
        
        total_sek = sum(o['belopp_sek'] for o in orders)
        
        col1, col2, col3 = st.columns(3)
        with col1:
            st.metric("Orders", len(orders))
        with col2:
            st.metric("Total SEK", f"{total_sek:,.0f}")
        with col3:
            if wow_data:
                delta_str = f"{wow_data['net_count']:+d} orders"
                st.metric("vs last week", f"{format_sek(wow_data['net_amount'])}", delta_str)
            else:
                st.metric("vs last week", "—")
        
        st.markdown("<div style='height: 16px'></div>", unsafe_allow_html=True)
        _section_label("Warnings")
        
        aging = analyze_order_aging(orders)
        large = analyze_large_orders(orders)
        top_5, top_3_pct, _ = analyze_customer_concentration(orders)
        partial_inv = [o for o in orders if 'partial inv' in str(o['fakt_status']).lower()]
        
        alerts = []
        
        if aging:
            alerts.append({'icon': '⏰', 'text': f'{len(aging)} older >3mo', 'status': 'warning'})
        else:
            alerts.append({'icon': '✓', 'text': 'No old orders', 'status': 'success'})
        
        if large:
            alerts.append({'icon': '💰', 'text': f'{len(large)} >100k', 'status': 'warning'})
        else:
            alerts.append({'icon': '✓', 'text': 'No large orders', 'status': 'success'})
        
        if top_3_pct > 50:
            alerts.append({'icon': '📊', 'text': f'Top3 = {top_3_pct:.0f}%', 'status': 'warning'})
        else:
            alerts.append({'icon': '✓', 'text': 'Diversified', 'status': 'success'})
        
        if partial_inv:
            alerts.append({'icon': '📝', 'text': f'{len(partial_inv)} partial inv', 'status': 'warning'})
        else:
            alerts.append({'icon': '✓', 'text': 'No partial inv', 'status': 'success'})
        
        _alert_grid(alerts)
        
        _section_label("Reports")
        
        col1, col2 = st.columns(2)
        
        with col1:
            _dashboard_button(results['dashboard'])
        
        with col2:
            st.download_button(
                label="📑 Download Excel",
                data=results['workbook'],
                file_name=f"HYAB_Order_Book_{datetime.now().strftime('%Y%m%d')}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True
            )


# =============================================================================
# SALES MODE
# =============================================================================

elif mode == "Sales":
    _section_label("Files")
    col1, col2 = st.columns(2)
    with col1:
        raw_file = st.file_uploader("This month raw data", type=['xlsx'], key="sales_raw")
    with col2:
        master_file = st.file_uploader("Master file (optional)", type=['xlsx'], key="sales_master")
    
    st.markdown("<div style='height: 8px'></div>", unsafe_allow_html=True)
    
    if st.button("Process", type="primary", disabled=not raw_file, use_container_width=True):
        if raw_file:
            try:
                wb_raw = openpyxl.load_workbook(raw_file)
                
                if 'Sales' not in wb_raw.sheetnames:
                    st.error("Could not find 'Sales' sheet")
                else:
                    with st.spinner("Processing..."):
                        sales = parse_sales_data(wb_raw['Sales'])
                        
                        master_articles = None
                        
                        if master_file:
                            wb_master = openpyxl.load_workbook(master_file, data_only=True)
                            master_articles, _ = load_master_lists(wb_master)
                        
                        wb_out, stats = create_sales_output(sales, master_articles=master_articles)
                        
                        # Generate dashboard
                        dashboard_html = create_sales_dashboard(sales, stats)
                    
                    st.session_state['sales_results'] = {
                        'stats': stats,
                        'workbook': to_excel_bytes(wb_out),
                        'dashboard': dashboard_html,
                    }
                    st.rerun()
            
            except Exception as e:
                st.error(f"Error: {str(e)}")
    
    if 'sales_results' in st.session_state:
        results = st.session_state['sales_results']
        stats = results['stats']
        
        _success_banner()
        
        col1, col2 = st.columns(2)
        with col1:
            st.metric("Rows", stats['processed'])
        with col2:
            st.metric("Total", f"{stats['total']:,.0f} SEK")
        
        if stats['new_articles']:
            st.markdown(f'<div class="alert-box alert-danger" style="margin: 16px 0; text-align: center;"><span class="icon">🆕</span> {len(stats["new_articles"])} new articles to add</div>', unsafe_allow_html=True)
        else:
            st.markdown('<div class="alert-box alert-success" style="margin: 16px 0; text-align: center;"><span class="icon">✓</span> All articles matched</div>', unsafe_allow_html=True)
        
        _section_label("Reports")
        
        col1, col2 = st.columns(2)
        
        with col1:
            _dashboard_button(results['dashboard'])
        
        with col2:
            st.download_button(
                label="📑 Download Excel",
                data=results['workbook'],
                file_name=f"HYAB_Sales_{datetime.now().strftime('%Y%m')}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True
            )


# =============================================================================
# INTELLIGENCE MODE (ENHANCED)
# =============================================================================

else:  # Intelligence mode
    st.markdown("""
    <div style="background: #E8F4FD; border-left: 3px solid #1F4E79; padding: 12px 16px; margin-bottom: 16px;">
        <strong>Sales Intelligence Report</strong><br>
        <span style="font-size: 13px; color: #666;">
        Upload your Sales_work_file.xlsx to generate a customer health report with 
        analysis, charts, and action items.
        </span>
    </div>
    """, unsafe_allow_html=True)
    
    _section_label("Master File")
    master_file = st.file_uploader(
        "Sales_work_file.xlsx", 
        type=['xlsx'], 
        key="intel_master",
        help="Your master sales file with 'Försäljning per kund' sheet"
    )
    
    st.markdown("<div style='height: 8px'></div>", unsafe_allow_html=True)
    
    if st.button("Generate Report", type="primary", disabled=not master_file, use_container_width=True):
        if master_file:
            try:
                with st.spinner("Analyzing (this may take a moment for large files)..."):
                    wb = openpyxl.load_workbook(master_file, data_only=True)
                    customers, error = parse_sales_master(wb)
                    
                    if error:
                        st.error(error)
                    else:
                        analysis = analyze_sales_intelligence(customers)
                        wb_out = create_intelligence_report(analysis)
                        html_dashboard = create_html_dashboard(analysis)
                        
                        st.session_state['intel_results'] = {
                            'analysis': analysis,
                            'workbook': to_excel_bytes(wb_out),
                            'html_dashboard': html_dashboard,
                        }
                        st.rerun()
            
            except Exception as e:
                st.error(f"Error: {str(e)}")
    
    if 'intel_results' in st.session_state:
        results = st.session_state['intel_results']
        analysis = results['analysis']
        
        # =================================================================
        # NARRATIVE SUMMARY
        # =================================================================
        
        # Generate narrative
        growth_status = "up" if analysis['pct_change'] >= 0 else "down"
        growth_word = "growth" if analysis['pct_change'] >= 0 else "decline"
        
        # Determine overall health
        net_movement = analysis['growth_revenue'] + analysis['new_revenue'] - analysis['churn_revenue'] - analysis['decline_revenue']
        if net_movement > 500000:
            health_summary = "strong momentum"
            health_color = "#2D6A4F"
        elif net_movement > 0:
            health_summary = "modest growth"
            health_color = "#2D6A4F"
        elif net_movement > -500000:
            health_summary = "slight headwinds"
            health_color = "#9A6700"
        else:
            health_summary = "significant pressure"
            health_color = "#9B2C2C"
        
        # Build narrative
        narrative = f"""
        <div style="background: white; border: 1px solid #E2E0DC; padding: 20px; margin-bottom: 20px;">
            <div style="font-size: 13px; color: #6B7280; text-transform: uppercase; letter-spacing: 0.05em; margin-bottom: 8px;">
                Executive Summary
            </div>
            <div style="font-size: 17px; line-height: 1.6; color: #1B2A41;">
                HYAB's rolling 12-month sales stand at <strong>{analysis['total_now']/1_000_000:.1f}M SEK</strong>, 
                {growth_status} <strong>{abs(analysis['pct_change']):.1f}%</strong> year-over-year. 
                The customer base shows <span style="color: {health_color}; font-weight: 600;">{health_summary}</span>.
            </div>
        """
        
        # Add specific insights
        insights = []
        
        if analysis['churned']:
            biggest_churn = analysis['churned'][0]
            insights.append(f"<span style='color: #9B2C2C;'>⚠️</span> <strong>{len(analysis['churned'])} customers churned</strong> — {biggest_churn['kund']} alone was worth {biggest_churn['ltm_prev']/1000:.0f}k SEK")
        
        if analysis['declining']:
            total_decline = analysis['decline_revenue']
            insights.append(f"<span style='color: #9A6700;'>📉</span> <strong>{len(analysis['declining'])} customers declining</strong> — representing {total_decline/1000:.0f}k SEK at risk")
        
        if analysis['growing']:
            top_grower = analysis['growing'][0]
            insights.append(f"<span style='color: #2D6A4F;'>📈</span> <strong>{len(analysis['growing'])} customers growing</strong> — {top_grower['kund']} up {top_grower['change']/1000:.0f}k SEK")
        
        if analysis['new_customers']:
            insights.append(f"<span style='color: #2D6A4F;'>🆕</span> <strong>{len(analysis['new_customers'])} new customers</strong> — bringing in {analysis['new_revenue']/1000:.0f}k SEK")
        
        if insights:
            narrative += "<div style='margin-top: 16px; font-size: 14px; line-height: 1.8;'>"
            for insight in insights:
                narrative += f"<div style='margin-bottom: 6px;'>{insight}</div>"
            narrative += "</div>"
        
        narrative += "</div>"
        
        st.markdown(narrative, unsafe_allow_html=True)
        
        # =================================================================
        # KEY METRICS ROW
        # =================================================================
        
        col1, col2, col3, col4 = st.columns(4)
        with col1:
            st.metric("LTM Sales", f"{analysis['total_now']/1_000_000:.1f}M")
        with col2:
            st.metric("YoY Change", f"{analysis['pct_change']:+.1f}%")
        with col3:
            st.metric("Active", f"{len(analysis['active'])}")
        with col4:
            concentration = analysis['top10_pct']
            st.metric("Top 10 %", f"{concentration:.0f}%")
        
        st.markdown("<div style='height: 20px'></div>", unsafe_allow_html=True)
        
        # =================================================================
        # CHARTS
        # =================================================================
        
        _section_label("Customer Health")
        
        # Revenue Waterfall Chart
        waterfall_data = [
            ("Prior Year", analysis['total_prev'], "total"),
            ("Churn Loss", -analysis['churn_revenue'], "loss"),
            ("Decline Loss", -analysis['decline_revenue'], "loss"),
            ("Growth Gain", analysis['growth_revenue'], "gain"),
            ("New Customers", analysis['new_revenue'], "gain"),
            ("Current Year", analysis['total_now'], "total"),
        ]
        
        fig_waterfall = go.Figure(go.Waterfall(
            name="Revenue",
            orientation="v",
            measure=["absolute", "relative", "relative", "relative", "relative", "total"],
            x=[d[0] for d in waterfall_data],
            y=[d[1] for d in waterfall_data],
            textposition="outside",
            text=[f"{d[1]/1_000_000:.1f}M" if abs(d[1]) >= 1_000_000 else f"{d[1]/1_000:.0f}k" for d in waterfall_data],
            connector={"line": {"color": "#E2E0DC"}},
            decreasing={"marker": {"color": "#E57373"}},
            increasing={"marker": {"color": "#81C784"}},
            totals={"marker": {"color": "#1F4E79"}},
        ))
        
        fig_waterfall.update_layout(
            title=None,
            showlegend=False,
            height=300,
            margin=dict(l=20, r=20, t=20, b=20),
            font=dict(family="Source Sans 3, sans-serif", size=12),
            plot_bgcolor="white",
            yaxis=dict(
                showgrid=True,
                gridcolor="#F0F0F0",
                tickformat=",.0f",
                title=None,
            ),
            xaxis=dict(title=None),
        )
        
        st.plotly_chart(fig_waterfall, use_container_width=True)
        
        # Customer Movement Donut
        col1, col2 = st.columns(2)
        
        with col1:
            # Customer status breakdown
            status_data = {
                'Status': ['Stable', 'Growing', 'Declining', 'Churned', 'New'],
                'Count': [
                    len(analysis['active']) - len(analysis['growing']) - len(analysis['declining']),
                    len(analysis['growing']),
                    len(analysis['declining']),
                    len(analysis['churned']),
                    len(analysis['new_customers']),
                ],
                'Color': ['#90A4AE', '#81C784', '#FFB74D', '#E57373', '#64B5F6']
            }
            
            fig_donut = go.Figure(data=[go.Pie(
                labels=status_data['Status'],
                values=status_data['Count'],
                hole=0.6,
                marker_colors=status_data['Color'],
                textinfo='label+value',
                textposition='outside',
                showlegend=False,
            )])
            
            fig_donut.update_layout(
                title=dict(text="Customer Status", font=dict(size=13), x=0.5),
                height=280,
                margin=dict(l=20, r=20, t=40, b=20),
                font=dict(family="Source Sans 3, sans-serif", size=11),
                annotations=[dict(
                    text=f"{len(analysis['active'])}<br>Active",
                    x=0.5, y=0.5,
                    font_size=16,
                    showarrow=False
                )]
            )
            
            st.plotly_chart(fig_donut, use_container_width=True)
        
        with col2:
            # Top 10 customers bar chart
            top10 = analysis['top20'][:10]
            
            fig_bar = go.Figure(data=[go.Bar(
                x=[c['ltm_now']/1000 for c in top10],
                y=[c['kund'][:25] + ('...' if len(c['kund']) > 25 else '') for c in top10],
                orientation='h',
                marker_color=['#81C784' if c['change'] > 0 else '#E57373' if c['change'] < 0 else '#90A4AE' for c in top10],
                text=[f"{c['ltm_now']/1000:.0f}k" for c in top10],
                textposition='outside',
            )])
            
            fig_bar.update_layout(
                title=dict(text="Top 10 Customers (SEK)", font=dict(size=13), x=0.5),
                height=280,
                margin=dict(l=10, r=60, t=40, b=20),
                font=dict(family="Source Sans 3, sans-serif", size=10),
                xaxis=dict(showgrid=True, gridcolor="#F0F0F0", title=None),
                yaxis=dict(title=None, autorange="reversed"),
                plot_bgcolor="white",
                showlegend=False,
            )
            
            st.plotly_chart(fig_bar, use_container_width=True)
        
        st.markdown("<div style='height: 10px'></div>", unsafe_allow_html=True)
        
        # =================================================================
        # ACTION ITEMS
        # =================================================================
        
        _section_label("Action Items")
        
        # Priority calls
        if analysis['churned']:
            st.markdown("""
            <div style="background: #FED7D7; border-left: 4px solid #9B2C2C; padding: 16px; margin-bottom: 12px;">
                <div style="font-weight: 600; color: #9B2C2C; margin-bottom: 8px;">🔴 PRIORITY: Call Churned Customers</div>
                <div style="font-size: 13px; color: #666; margin-bottom: 12px;">
                    These customers bought last year but have stopped. Find out why.
                </div>
            """, unsafe_allow_html=True)
            
            for i, c in enumerate(analysis['churned'][:5], 1):
                st.markdown(f"""
                <div style="display: flex; justify-content: space-between; padding: 8px 0; border-bottom: 1px solid #F5C6CB;">
                    <span><strong>{i}. {c['kund']}</strong></span>
                    <span style="color: #9B2C2C; font-weight: 500;">Lost {c['ltm_prev']:,.0f} SEK</span>
                </div>
                """, unsafe_allow_html=True)
            
            st.markdown("</div>", unsafe_allow_html=True)
        
        # At-risk customers
        if analysis['declining']:
            st.markdown("""
            <div style="background: #FEF3CD; border-left: 4px solid #9A6700; padding: 16px; margin-bottom: 12px;">
                <div style="font-weight: 600; color: #9A6700; margin-bottom: 8px;">⚠️ WATCH: Declining Customers</div>
                <div style="font-size: 13px; color: #666; margin-bottom: 12px;">
                    Still buying, but spending less. Reach out before they churn.
                </div>
            """, unsafe_allow_html=True)
            
            for i, c in enumerate(analysis['declining'][:5], 1):
                pct = (c['change'] / c['ltm_prev'] * 100) if c['ltm_prev'] > 0 else 0
                st.markdown(f"""
                <div style="display: flex; justify-content: space-between; padding: 8px 0; border-bottom: 1px solid #F5DEB3;">
                    <span><strong>{i}. {c['kund']}</strong></span>
                    <span style="color: #9A6700; font-weight: 500;">{c['change']:,.0f} SEK ({pct:.0f}%)</span>
                </div>
                """, unsafe_allow_html=True)
            
            st.markdown("</div>", unsafe_allow_html=True)
        
        # Wins to celebrate
        if analysis['growing'] or analysis['new_customers']:
            st.markdown("""
            <div style="background: #D8F3DC; border-left: 4px solid #2D6A4F; padding: 16px; margin-bottom: 12px;">
                <div style="font-weight: 600; color: #2D6A4F; margin-bottom: 8px;">🎉 CELEBRATE: Growth Wins</div>
                <div style="font-size: 13px; color: #666; margin-bottom: 12px;">
                    Understand what's working. Can you replicate it?
                </div>
            """, unsafe_allow_html=True)
            
            # Mix of top growers and new customers
            wins = []
            for c in analysis['growing'][:3]:
                wins.append(('growth', c['kund'], c['change']))
            for c in analysis['new_customers'][:2]:
                wins.append(('new', c['kund'], c['ltm_now']))
            
            for i, (wtype, name, amount) in enumerate(wins[:5], 1):
                label = "NEW" if wtype == 'new' else "↑"
                st.markdown(f"""
                <div style="display: flex; justify-content: space-between; padding: 8px 0; border-bottom: 1px solid #A8D5BA;">
                    <span><strong>{i}. {name}</strong> <span style="background: #2D6A4F; color: white; padding: 2px 6px; font-size: 10px; border-radius: 2px;">{label}</span></span>
                    <span style="color: #2D6A4F; font-weight: 500;">+{amount:,.0f} SEK</span>
                </div>
                """, unsafe_allow_html=True)
            
            st.markdown("</div>", unsafe_allow_html=True)
        
        st.markdown("<div style='height: 16px'></div>", unsafe_allow_html=True)
        
        # =================================================================
        # DETAILED LISTS (Expandable)
        # =================================================================
        
        with st.expander(f"📋 All Churned Customers ({len(analysis['churned'])})"):
            if analysis['churned']:
                for c in analysis['churned']:
                    st.markdown(f"**{c['kund']}** — was {c['ltm_prev']:,.0f} SEK")
            else:
                st.markdown("✓ No churned customers")
        
        with st.expander(f"📋 All Declining Customers ({len(analysis['declining'])})"):
            if analysis['declining']:
                for c in analysis['declining'][:30]:
                    pct = (c['change'] / c['ltm_prev'] * 100) if c['ltm_prev'] > 0 else 0
                    st.markdown(f"**{c['kund']}** — {c['change']:,.0f} SEK ({pct:.0f}%)")
            else:
                st.markdown("✓ No declining customers")
        
        with st.expander(f"📋 All Growing Customers ({len(analysis['growing'])})"):
            for c in analysis['growing'][:30]:
                st.markdown(f"**{c['kund']}** — +{c['change']:,.0f} SEK")
        
        with st.expander(f"📋 All New Customers ({len(analysis['new_customers'])})"):
            for c in analysis['new_customers']:
                st.markdown(f"**{c['kund']}** — {c['ltm_now']:,.0f} SEK")
        
        st.markdown("<div style='height: 16px'></div>", unsafe_allow_html=True)
        
        # =================================================================
        # DOWNLOAD
        # =================================================================
        
        _section_label("Reports")
        
        col1, col2 = st.columns(2)
        
        with col1:
            _dashboard_button(results['html_dashboard'])
            st.caption("Opens in new tab — share with Colin")
        
        with col2:
            st.download_button(
                label="📑 Download Excel",
                data=results['workbook'],
                file_name=f"HYAB_Sales_Intelligence_{datetime.now().strftime('%Y%m%d')}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
            )
            st.caption("Full data export")


# =============================================================================
# FOOTER
# =============================================================================

st.markdown("---")

with st.expander("What does each mode do?"):
    st.markdown("""
**Order Book** (weekly)
- Cleans raw order data from Briefcase
- Week-over-week comparison
- Aging orders, large orders, concentration warnings

**Sales** (monthly)
- Cleans raw sales data for pasting into master
- Identifies new articles not in master

**Intelligence** (monthly/quarterly)
- Analyzes your Sales_work_file.xlsx master
- Shows churned, declining, growing customers
- Revenue impact analysis
- Top 20 customer concentration
    """)
