"""
Investment Tracker - Flask Backend
Reads and writes all trade data to investment_data.xlsx
"""
from flask import Flask, request, jsonify, send_from_directory
import pandas as pd
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from datetime import datetime, timedelta
import os
import sys
try:
    import yfinance as yf
    HAS_YF = True
except ImportError:
    HAS_YF = False

app = Flask(__name__, static_folder='.')

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
EXCEL_FILE = os.path.join(BASE_DIR, 'investment_data.xlsx')

OPTION_COLS  = ['ID','Trade Date','Ticker','Expiry Date','Strike','Premium','Contracts','Collateral','Status','Close Date','Close Premium','P&L','Notes']
ETF_COLS     = ['ID','Trade Date','Ticker','Entry Price','Quantity','Exit Date','Exit Price','Status','P&L','Notes']
STOCK_COLS   = ['ID','Trade Date','Ticker','Entry Price','Quantity','Exit Date','Exit Price','Status','P&L','Notes']
SETTINGS_COLS     = ['Key','Value']
WITHDRAWAL_COLS   = ['ID','Date','Month','Amount','Notes']

# FOMC 2026 decision days (second day of each meeting — rate announcement)
FOMC_DATES_2026 = {
    '2026-01-29', '2026-03-19', '2026-04-29', '2026-05-07',
    '2026-06-18', '2026-07-30', '2026-09-17', '2026-11-05', '2026-12-10'
}

HEADER_FILL  = PatternFill('solid', start_color='1F3864')
HEADER_FONT  = Font(bold=True, color='FFFFFF', name='Arial', size=10)
CELL_FONT    = Font(name='Arial', size=10)
ALT_FILL     = PatternFill('solid', start_color='EBF1F8')
THIN_BORDER  = Border(
    left=Side(style='thin', color='CCCCCC'),
    right=Side(style='thin', color='CCCCCC'),
    top=Side(style='thin', color='CCCCCC'),
    bottom=Side(style='thin', color='CCCCCC')
)

def style_sheet(ws, col_widths):
    for col_idx, (header, width) in enumerate(col_widths.items(), start=1):
        cell = ws.cell(row=1, column=col_idx)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal='center', vertical='center')
        cell.border = THIN_BORDER
        ws.column_dimensions[get_column_letter(col_idx)].width = width
    ws.row_dimensions[1].height = 22
    ws.freeze_panes = 'A2'

def init_excel():
    if os.path.exists(EXCEL_FILE):
        return
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    # Options sheet
    ws_opt = wb.create_sheet('Options')
    ws_opt.append(OPTION_COLS)
    style_sheet(ws_opt, {
        'ID': 6, 'Trade Date': 13, 'Ticker': 9, 'Expiry Date': 13,
        'Strike': 9, 'Premium': 10, 'Contracts': 10, 'Collateral': 12,
        'Status': 12, 'Close Date': 13, 'Close Premium': 14, 'P&L': 10, 'Notes': 22
    })

    # ETFs sheet
    ws_etf = wb.create_sheet('ETFs')
    ws_etf.append(ETF_COLS)
    style_sheet(ws_etf, {
        'ID': 6, 'Trade Date': 13, 'Ticker': 9, 'Entry Price': 12,
        'Quantity': 10, 'Exit Date': 13, 'Exit Price': 11, 'Status': 11, 'P&L': 10, 'Notes': 22
    })

    # Stocks sheet
    ws_stk = wb.create_sheet('Stocks')
    ws_stk.append(STOCK_COLS)
    style_sheet(ws_stk, {
        'ID': 6, 'Trade Date': 13, 'Ticker': 9, 'Entry Price': 12,
        'Quantity': 10, 'Exit Date': 13, 'Exit Price': 11, 'Status': 11, 'P&L': 10, 'Notes': 22
    })

    # Settings sheet
    ws_set = wb.create_sheet('Settings')
    ws_set.append(SETTINGS_COLS)
    style_sheet(ws_set, {'Key': 28, 'Value': 18})
    defaults = [
        ('Total Capital', 100000),
        ('Monthly Goal Min', 3000),
        ('Monthly Goal Max', 4000),
    ]
    for key, val in defaults:
        ws_set.append([key, val])

    # Withdrawals sheet
    ws_w = wb.create_sheet('Withdrawals')
    ws_w.append(WITHDRAWAL_COLS)
    style_sheet(ws_w, {'ID': 6, 'Date': 13, 'Month': 12, 'Amount': 12, 'Notes': 30})

    wb.save(EXCEL_FILE)
    print(f"Created {EXCEL_FILE}")


def read_sheet(sheet_name):
    try:
        df = pd.read_excel(EXCEL_FILE, sheet_name=sheet_name, dtype=str)
        df = df.where(pd.notna(df), None)
        return df.to_dict(orient='records')
    except Exception as e:
        print(f"Error reading {sheet_name}: {e}")
        return []


def get_next_id(sheet_name):
    try:
        df = pd.read_excel(EXCEL_FILE, sheet_name=sheet_name, dtype={'ID': str})
        if df.empty or 'ID' not in df.columns:
            return 1
        ids = pd.to_numeric(df['ID'], errors='coerce').dropna()
        return int(ids.max()) + 1 if not ids.empty else 1
    except:
        return 1


def write_row(sheet_name, row_data, cols):
    wb = openpyxl.load_workbook(EXCEL_FILE)
    ws = wb[sheet_name]
    row = [row_data.get(col) for col in cols]
    ws.append(row)
    # Style the new row
    new_row = ws.max_row
    use_alt = (new_row % 2 == 0)
    for col_idx in range(1, len(cols) + 1):
        cell = ws.cell(row=new_row, column=col_idx)
        cell.font = CELL_FONT
        cell.border = THIN_BORDER
        cell.alignment = Alignment(vertical='center')
        if use_alt:
            cell.fill = ALT_FILL
    # Withdrawals sheet
    ws_w = wb.create_sheet('Withdrawals')
    ws_w.append(WITHDRAWAL_COLS)
    style_sheet(ws_w, {'ID': 6, 'Date': 13, 'Month': 12, 'Amount': 12, 'Notes': 30})

    wb.save(EXCEL_FILE)


def update_row(sheet_name, row_id, row_data, cols):
    wb = openpyxl.load_workbook(EXCEL_FILE)
    ws = wb[sheet_name]
    for row in ws.iter_rows(min_row=2):
        if str(row[0].value) == str(row_id):
            for col_idx, col_name in enumerate(cols):
                if col_name in row_data:
                    row[col_idx].value = row_data[col_name]
            break
    # Withdrawals sheet
    ws_w = wb.create_sheet('Withdrawals')
    ws_w.append(WITHDRAWAL_COLS)
    style_sheet(ws_w, {'ID': 6, 'Date': 13, 'Month': 12, 'Amount': 12, 'Notes': 30})

    wb.save(EXCEL_FILE)


def delete_row(sheet_name, row_id):
    wb = openpyxl.load_workbook(EXCEL_FILE)
    ws = wb[sheet_name]
    for idx, row in enumerate(ws.iter_rows(min_row=2), start=2):
        if str(row[0].value) == str(row_id):
            ws.delete_rows(idx)
            break
    # Withdrawals sheet
    ws_w = wb.create_sheet('Withdrawals')
    ws_w.append(WITHDRAWAL_COLS)
    style_sheet(ws_w, {'ID': 6, 'Date': 13, 'Month': 12, 'Amount': 12, 'Notes': 30})

    wb.save(EXCEL_FILE)


def get_settings():
    try:
        df = pd.read_excel(EXCEL_FILE, sheet_name='Settings', dtype=str)
        return {row['Key']: row['Value'] for _, row in df.iterrows() if pd.notna(row['Key'])}
    except:
        return {'Total Capital': '100000', 'Monthly Goal Min': '3000', 'Monthly Goal Max': '4000'}


# ── Watchlist helpers ─────────────────────────────────────────────────────────

WATCHLIST_COLS = ['Ticker', 'Name', 'Category', 'Added Date', 'Notes']
WATCHLIST_CATEGORIES = ['Big Tech', 'Semiconductors', 'Leveraged ETF', 'Other']

def read_watchlist():
    try:
        df = pd.read_excel(EXCEL_FILE, sheet_name='Watchlist', dtype=str)
        df = df.where(pd.notna(df), '')
        return df.to_dict(orient='records')
    except:
        return []

def ticker_exists(ticker):
    wl = read_watchlist()
    return any(str(r.get('Ticker', '')).upper() == ticker.upper() for r in wl)

def add_to_watchlist(ticker, name, category, notes=''):
    wb  = openpyxl.load_workbook(EXCEL_FILE)
    ws  = wb['Watchlist']
    new_row = [ticker.upper(), name, category, datetime.now().strftime('%Y-%m-%d'), notes]
    ws.append(new_row)
    row_num = ws.max_row
    use_alt = row_num % 2 == 0
    CELL_FONT_WL   = Font(name='Arial', size=10)
    ALT_FILL_WL    = PatternFill('solid', start_color='EBF1F8')
    for col_idx in range(1, 6):
        cell = ws.cell(row=row_num, column=col_idx)
        cell.font = CELL_FONT_WL
        cell.border = THIN_BORDER
        cell.alignment = Alignment(vertical='center')
        if use_alt:
            cell.fill = ALT_FILL_WL
    # Withdrawals sheet
    ws_w = wb.create_sheet('Withdrawals')
    ws_w.append(WITHDRAWAL_COLS)
    style_sheet(ws_w, {'ID': 6, 'Date': 13, 'Month': 12, 'Amount': 12, 'Notes': 30})

    wb.save(EXCEL_FILE)

def remove_from_watchlist(ticker):
    wb = openpyxl.load_workbook(EXCEL_FILE)
    ws = wb['Watchlist']
    for idx, row in enumerate(ws.iter_rows(min_row=2), start=2):
        if str(row[0].value or '').upper() == ticker.upper():
            ws.delete_rows(idx)
            break
    # Withdrawals sheet
    ws_w = wb.create_sheet('Withdrawals')
    ws_w.append(WITHDRAWAL_COLS)
    style_sheet(ws_w, {'ID': 6, 'Date': 13, 'Month': 12, 'Amount': 12, 'Notes': 30})

    wb.save(EXCEL_FILE)


# ── Routes ────────────────────────────────────────────────────────────────────

@app.route('/')
def index():
    return send_from_directory(BASE_DIR, 'index.html')

@app.route('/api/settings', methods=['GET'])
def api_settings():
    return jsonify(get_settings())

@app.route('/api/settings', methods=['PUT'])
def api_update_settings():
    data = request.json
    wb = openpyxl.load_workbook(EXCEL_FILE)
    ws = wb['Settings']
    existing_keys = []
    for row in ws.iter_rows(min_row=2):
        key = row[0].value
        if key:
            existing_keys.append(key)
            if key in data:
                row[1].value = data[key]
    # Add any new keys not already in the sheet
    for key, val in data.items():
        if key not in existing_keys:
            ws.append([key, val])
    # Withdrawals sheet
    ws_w = wb.create_sheet('Withdrawals')
    ws_w.append(WITHDRAWAL_COLS)
    style_sheet(ws_w, {'ID': 6, 'Date': 13, 'Month': 12, 'Amount': 12, 'Notes': 30})

    wb.save(EXCEL_FILE)
    return jsonify({'status': 'ok'})


# ── Options ───────────────────────────────────────────────────────────────────

@app.route('/api/options', methods=['GET'])
def get_options():
    return jsonify(read_sheet('Options'))

@app.route('/api/options', methods=['POST'])
def add_option():
    data = request.json
    data['ID'] = get_next_id('Options')
    # Auto-calculate P&L if closed/expired
    data['P&L'] = _calc_option_pnl(data)
    write_row('Options', data, OPTION_COLS)
    return jsonify({'status': 'ok', 'id': data['ID']})

@app.route('/api/options/<int:trade_id>', methods=['PUT'])
def update_option(trade_id):
    data = request.json
    data['P&L'] = _calc_option_pnl(data)
    update_row('Options', trade_id, data, OPTION_COLS)
    return jsonify({'status': 'ok'})

@app.route('/api/options/<int:trade_id>', methods=['DELETE'])
def delete_option(trade_id):
    delete_row('Options', trade_id)
    return jsonify({'status': 'ok'})


def _calc_option_pnl(data):
    status = data.get('Status', '')
    try:
        if status in ('Expired', 'Closed'):
            premium = float(data.get('Premium') or 0)
            close_prem = float(data.get('Close Premium') or 0)
            contracts = float(data.get('Contracts') or 0)
            return round((premium - close_prem) * contracts * 100, 2)
        elif status == 'Assigned':
            premium = float(data.get('Premium') or 0)
            contracts = float(data.get('Contracts') or 0)
            # Assigned: full premium forfeited, show as 0 (collateral at risk)
            return round(premium * contracts * 100, 2)
    except:
        pass
    return data.get('P&L')


# ── ETFs ──────────────────────────────────────────────────────────────────────

@app.route('/api/etfs', methods=['GET'])
def get_etfs():
    return jsonify(read_sheet('ETFs'))

@app.route('/api/etfs', methods=['POST'])
def add_etf():
    data = request.json
    data['ID'] = get_next_id('ETFs')
    data['P&L'] = _calc_equity_pnl(data)
    write_row('ETFs', data, ETF_COLS)
    return jsonify({'status': 'ok', 'id': data['ID']})

@app.route('/api/etfs/<int:trade_id>', methods=['PUT'])
def update_etf(trade_id):
    data = request.json
    data['P&L'] = _calc_equity_pnl(data)
    update_row('ETFs', trade_id, data, ETF_COLS)
    return jsonify({'status': 'ok'})

@app.route('/api/etfs/<int:trade_id>', methods=['DELETE'])
def delete_etf(trade_id):
    delete_row('ETFs', trade_id)
    return jsonify({'status': 'ok'})


# ── Stocks ────────────────────────────────────────────────────────────────────

@app.route('/api/stocks', methods=['GET'])
def get_stocks():
    return jsonify(read_sheet('Stocks'))

@app.route('/api/stocks', methods=['POST'])
def add_stock():
    data = request.json
    data['ID'] = get_next_id('Stocks')
    data['P&L'] = _calc_equity_pnl(data)
    write_row('Stocks', data, STOCK_COLS)
    return jsonify({'status': 'ok', 'id': data['ID']})

@app.route('/api/stocks/<int:trade_id>', methods=['PUT'])
def update_stock(trade_id):
    data = request.json
    data['P&L'] = _calc_equity_pnl(data)
    update_row('Stocks', trade_id, data, STOCK_COLS)
    return jsonify({'status': 'ok'})

@app.route('/api/stocks/<int:trade_id>', methods=['DELETE'])
def delete_stock(trade_id):
    delete_row('Stocks', trade_id)
    return jsonify({'status': 'ok'})


def _calc_equity_pnl(data):
    status = data.get('Status', '')
    try:
        if status == 'Closed':
            entry = float(data.get('Entry Price') or 0)
            exit_ = float(data.get('Exit Price') or 0)
            qty   = float(data.get('Quantity') or 0)
            return round((exit_ - entry) * qty, 2)
    except:
        pass
    return data.get('P&L')


# ── Summary ───────────────────────────────────────────────────────────────────

def _calc_monthly_income(options, etfs, stocks, month):
    income = 0
    for t in options:
        close_date = t.get('Close Date') or t.get('Expiry Date') or ''
        if close_date and str(close_date)[:7] == month and t.get('Status') in ('Expired', 'Closed', 'Assigned'):
            try: income += float(t.get('P&L') or 0)
            except: pass
    for trades in [etfs, stocks]:
        for t in trades:
            close_date = t.get('Exit Date') or ''
            if close_date and str(close_date)[:7] == month and t.get('Status') == 'Closed':
                try: income += float(t.get('P&L') or 0)
                except: pass
    return round(income, 2)

@app.route('/api/summary', methods=['GET'])
def get_summary():
    settings  = get_settings()
    total_cap = float(settings.get('Total Capital', 103264))  # Fixed — update manually when adding funds
    goal_min  = float(settings.get('Monthly Goal Min', 3000))
    goal_max  = float(settings.get('Monthly Goal Max', 4000))

    options = read_sheet('Options')
    etfs    = read_sheet('ETFs')
    stocks  = read_sheet('Stocks')

    now           = datetime.now()
    current_month = now.strftime('%Y-%m')
    sel_month     = request.args.get('month', current_month)

    # ── Capital breakdown (all derived from fixed Total Capital) ───────
    # Options collateral (open puts)
    collateral_used = sum(
        float(t.get('Collateral') or 0)
        for t in options if str(t.get('Status', '')).strip() == 'Open'
    )
    # ETF + Stock capital (cost basis of open positions)
    etf_capital = 0
    for t in (etfs + stocks):
        if str(t.get('Status', '')).strip() == 'Open':
            try:
                ep  = float(t.get('Entry Price') or 0)
                qty = float(t.get('Quantity') or 0)
                etf_capital += ep * qty
            except: pass
    etf_capital = round(etf_capital, 2)

    # Cash available derived from fixed total — always matches Robinhood
    cash_available = round(max(0, total_cap - collateral_used - etf_capital), 2)

    # ── Income for selected month ──────────────────────────────────────
    monthly_income = _calc_monthly_income(options, etfs, stocks, sel_month)

    # ── All-time P&L ──────────────────────────────────────────────────
    all_pnl = 0
    for t in options:
        if t.get('Status') in ('Expired', 'Closed', 'Assigned'):
            try: all_pnl += float(t.get('P&L') or 0)
            except: pass
    for trades in [etfs, stocks]:
        for t in trades:
            if t.get('Status') == 'Closed':
                try: all_pnl += float(t.get('P&L') or 0)
                except: pass

    # ── Win rate ──────────────────────────────────────────────────────
    all_closed = []
    for t in options:
        if t.get('Status') in ('Expired', 'Closed', 'Assigned'):
            try: all_closed.append(float(t.get('P&L') or 0))
            except: pass
    for trades in [etfs, stocks]:
        for t in trades:
            if t.get('Status') == 'Closed':
                try: all_closed.append(float(t.get('P&L') or 0))
                except: pass
    win_rate = round(sum(1 for p in all_closed if p > 0) / len(all_closed) * 100, 1) if all_closed else 0

    # ── Open positions ────────────────────────────────────────────────
    open_options = sum(1 for t in options if str(t.get('Status', '')).strip() == 'Open')
    open_etfs    = sum(1 for t in etfs    if str(t.get('Status', '')).strip() == 'Open')
    open_stocks  = sum(1 for t in stocks  if str(t.get('Status', '')).strip() == 'Open')

    # ── Monthly breakdown (last 6 months) ─────────────────────────────
    monthly = {}
    for t in options:
        date_str = t.get('Close Date') or t.get('Expiry Date') or ''
        if date_str and t.get('Status') in ('Expired', 'Closed', 'Assigned'):
            m = str(date_str)[:7]
            try: monthly[m] = monthly.get(m, 0) + float(t.get('P&L') or 0)
            except: pass
    for trades in [etfs, stocks]:
        for t in trades:
            date_str = t.get('Exit Date') or ''
            if date_str and t.get('Status') == 'Closed':
                m = str(date_str)[:7]
                try: monthly[m] = monthly.get(m, 0) + float(t.get('P&L') or 0)
                except: pass
    monthly_sorted = dict(sorted(monthly.items())[-6:])


    # ── YTD withdrawals ───────────────────────────────────────────────
    current_year = now.strftime('%Y')
    withdrawals  = read_withdrawals()
    ytd_withdrawn = sum(
        float(w.get('Amount') or 0)
        for w in withdrawals
        if str(w.get('Date', '') or w.get('Month', '')).startswith(current_year)
    )

    # ── Last month P&L (for pre-filling withdrawal log) ───────────────
    last_month = (now.replace(day=1) - timedelta(days=1)).strftime('%Y-%m')
    last_month_pnl = _calc_monthly_income(options, etfs, stocks, last_month)

    return jsonify({
        'total_capital': total_cap,
        'collateral_used': collateral_used,
        'etf_capital': etf_capital,
        'cash_available': cash_available,
        'collateral_pct': round(collateral_used / total_cap * 100, 1) if total_cap else 0,
        'etf_capital_pct': round(etf_capital / total_cap * 100, 1) if total_cap else 0,
        'cash_pct': round(cash_available / total_cap * 100, 1) if total_cap else 0,
        'monthly_income': monthly_income,
        'selected_month': sel_month,
        'current_month': current_month,
        'goal_min': goal_min,
        'goal_max': goal_max,
        'goal_pct': round(monthly_income / goal_max * 100, 1) if goal_max else 0,
        'all_time_pnl': round(all_pnl, 2),
        'win_rate': win_rate,
        'total_closed': len(all_closed),
        'open_options': open_options,
        'open_etfs': open_etfs,
        'open_stocks': open_stocks,
        'total_open': open_options + open_etfs + open_stocks,
        'monthly_breakdown': monthly_sorted,
        'ytd_withdrawn': round(ytd_withdrawn, 2),
        'last_month_pnl': round(last_month_pnl, 2)
    })


# ── Month list + activity ─────────────────────────────────────────────────────

@app.route('/api/months', methods=['GET'])
def get_months():
    options = read_sheet('Options')
    etfs    = read_sheet('ETFs')
    stocks  = read_sheet('Stocks')
    months  = set()
    months.add(datetime.now().strftime('%Y-%m'))
    for t in options:
        d = t.get('Close Date') or t.get('Expiry Date') or ''
        if d and t.get('Status') in ('Expired', 'Closed', 'Assigned'):
            months.add(str(d)[:7])
    for trades in [etfs, stocks]:
        for t in trades:
            d = t.get('Exit Date') or ''
            if d and t.get('Status') == 'Closed':
                months.add(str(d)[:7])
    return jsonify(sorted(months, reverse=True))


@app.route('/api/monthly-activity/<month>', methods=['GET'])
def get_monthly_activity(month):
    options = read_sheet('Options')
    etfs    = read_sheet('ETFs')
    stocks  = read_sheet('Stocks')
    activity = []

    for t in options:
        close_date = t.get('Close Date') or t.get('Expiry Date') or ''
        if close_date and str(close_date)[:7] == month and t.get('Status') in ('Expired', 'Closed', 'Assigned'):
            try:
                opt_type   = str(t.get('Type', 'Put')).strip().capitalize()
                opt_label  = f"{opt_type} Option"
                opt_detail = f"${t.get('Strike')} {opt_type} — {t.get('Contracts')} contract(s)"
                activity.append({
                    'type': opt_label, 'ticker': t.get('Ticker', ''),
                    'detail': opt_detail,
                    'close_date': str(close_date)[:10],
                    'status': t.get('Status'),
                    'pnl': float(t.get('P&L') or 0),
                    'notes': t.get('Notes', '')
                })
            except: pass

    for trades, label in [(etfs, 'ETF'), (stocks, 'Stock')]:
        for t in trades:
            close_date = t.get('Exit Date') or ''
            if close_date and str(close_date)[:7] == month and t.get('Status') == 'Closed':
                try:
                    activity.append({
                        'type': label, 'ticker': t.get('Ticker', ''),
                        'detail': f"{t.get('Quantity')} shares @ ${t.get('Entry Price')} → ${t.get('Exit Price')}",
                        'close_date': str(close_date)[:10],
                        'status': 'Closed',
                        'pnl': float(t.get('P&L') or 0),
                        'notes': t.get('Notes', '')
                    })
                except: pass

    activity.sort(key=lambda x: x['close_date'], reverse=True)
    total = round(sum(a['pnl'] for a in activity), 2)
    return jsonify({'month': month, 'activity': activity, 'total_pnl': total})


# ── Watchlist routes ─────────────────────────────────────────────────────────

@app.route('/api/watchlist', methods=['GET'])
def get_watchlist():
    return jsonify(read_watchlist())

@app.route('/api/watchlist', methods=['POST'])
def add_watchlist():
    data     = request.json
    ticker   = (data.get('Ticker') or '').strip().upper()
    name     = (data.get('Name') or '').strip()
    category = (data.get('Category') or 'Other').strip()
    notes    = (data.get('Notes') or '').strip()
    if not ticker:
        return jsonify({'error': 'Ticker is required'}), 400
    if ticker_exists(ticker):
        return jsonify({'error': f'{ticker} is already on your watchlist'}), 409
    add_to_watchlist(ticker, name, category, notes)
    return jsonify({'status': 'ok', 'ticker': ticker})

@app.route('/api/watchlist/<ticker>', methods=['DELETE'])
def delete_watchlist(ticker):
    if not ticker_exists(ticker):
        return jsonify({'error': f'{ticker} not found'}), 404
    remove_from_watchlist(ticker)
    return jsonify({'status': 'ok'})

@app.route('/api/watchlist/categories', methods=['GET'])
def get_watchlist_categories():
    return jsonify(WATCHLIST_CATEGORIES)


def _fetch_event_risk(fetch_set, price_cache):
    """Return list of event risk dicts for tickers: today/tomorrow (earnings + FOMC) + upcoming 14 days."""
    events   = []
    upcoming = []   # earnings 2-14 days out
    today     = datetime.now().date()
    tomorrow  = today + timedelta(days=1)
    horizon   = today + timedelta(days=14)
    today_str = today.strftime('%Y-%m-%d')

    # FOMC check
    if today_str in FOMC_DATES_2026:
        events.append({'type': 'macro', 'ticker': None,
                       'label': '🏦 Fed Rate Decision Today', 'severity': 'warning'})

    # Upcoming FOMC within 14 days
    for fomc_str in sorted(FOMC_DATES_2026):
        try:
            fomc_date = datetime.strptime(fomc_str, '%Y-%m-%d').date()
            if tomorrow <= fomc_date <= horizon:
                days_away = (fomc_date - today).days
                upcoming.append({'ticker': 'FED', 'date_str': fomc_date.strftime('%b %d'),
                                 'days_away': days_away, 'label': '🏦 Fed Decision'})
        except Exception:
            pass

    # Earnings check — reuse already-fetched yf.Ticker objects
    for ticker in fetch_set:
        try:
            tk_obj = price_cache.get(ticker, {}).get('tk')
            if not tk_obj:
                continue
            cal = tk_obj.calendar
            if not cal:
                continue
            earn_dates = cal.get('Earnings Date', [])
            if not isinstance(earn_dates, list):
                earn_dates = [earn_dates]
            for ed in earn_dates[:1]:
                try:
                    ed_date = ed.date() if hasattr(ed, 'date') else datetime.strptime(str(ed)[:10], '%Y-%m-%d').date()
                    if ed_date == today:
                        events.append({'type': 'earnings', 'ticker': ticker,
                                       'label': '🚨 Earnings Today', 'severity': 'danger'})
                    elif ed_date == tomorrow:
                        events.append({'type': 'earnings', 'ticker': ticker,
                                       'label': '⚠️ Earnings Tomorrow', 'severity': 'warning'})
                    elif tomorrow < ed_date <= horizon:
                        days_away = (ed_date - today).days
                        upcoming.append({'ticker': ticker, 'date_str': ed_date.strftime('%b %d'),
                                         'days_away': days_away, 'label': ticker})
                except Exception:
                    pass
        except Exception:
            pass

    # Sort upcoming by date
    upcoming.sort(key=lambda x: x['days_away'])
    return {'events': events, 'upcoming': upcoming}


# ── Market Brief ──────────────────────────────────────────────────────────────


# ── Withdrawals ───────────────────────────────────────────────────────────────

@app.route('/api/withdrawals', methods=['GET'])
def get_withdrawals():
    return jsonify(read_withdrawals())

@app.route('/api/withdrawals', methods=['POST'])
def add_withdrawal():
    data = request.json
    data['ID'] = get_next_withdrawal_id()
    # Auto-set Month from Date if not provided
    if not data.get('Month') and data.get('Date'):
        data['Month'] = str(data['Date'])[:7]
    write_row('Withdrawals', data, WITHDRAWAL_COLS)
    return jsonify({'status': 'ok', 'id': data['ID']})

@app.route('/api/withdrawals/<int:wid>', methods=['DELETE'])
def delete_withdrawal(wid):
    delete_row('Withdrawals', wid)
    return jsonify({'status': 'ok'})

@app.route('/api/brief', methods=['GET'])
def get_brief():
    try:
        return _get_brief_inner()
    except Exception as e:
        import traceback
        traceback.print_exc()
        # Return a valid JSON response so the frontend can display the error gracefully
        return jsonify({
            'positions': [],
            'alerts': [{'level': 'danger', 'msg': f'⚠️ Brief failed to load: {str(e)}'}],
            'news': [],
            'suggestions': [
                'There was an error loading the brief. Check the Terminal window for details.',
                f'Error: {str(e)}'
            ],
            'generated_at': datetime.now().strftime('%b %d, %Y %I:%M %p'),
            'error': str(e)
        })

def _get_brief_inner():
    if not HAS_YF:
        return jsonify({
            'portfolio_health': {'positions': [], 'alerts': [{'level': 'warning', 'msg': '⚠️ yfinance is not installed. Run: pip install yfinance and restart the server.'}]},
            'opportunities': [],
            'learning': {
                'topic': '📦 Setup Required',
                'why_now': 'yfinance is needed to fetch live prices and scan opportunities.',
                'concept': 'Stop the server, run: pip3 install yfinance in your terminal, then restart.',
                'how_to': ['Stop the server (Ctrl+C)', 'Run: pip3 install yfinance', 'Run: python3 server.py'],
                'rule': 'Live data requires yfinance to be installed.'
            },
            'market_pulse': {'news': []},
            'positions': [], 'alerts': [], 'news': [], 'suggestions': [],
            'generated_at': datetime.now().strftime('%b %d, %Y %I:%M %p')
        })

    options        = read_sheet('Options')
    etfs           = read_sheet('ETFs')
    stocks         = read_sheet('Stocks')
    watchlist_rows = read_watchlist()
    settings       = get_settings()

    open_options = [t for t in options if str(t.get('Status', '')).strip() == 'Open']
    open_puts    = [t for t in open_options if str(t.get('Type', 'Put')).strip().lower() != 'call']
    open_calls   = [t for t in open_options if str(t.get('Type', '')).strip().lower() == 'call']
    open_equity  = [t for t in (etfs + stocks) if str(t.get('Status', '')).strip() == 'Open']

    open_put_tickers    = list({str(t['Ticker']).strip().upper() for t in open_options if t.get('Ticker')})
    open_equity_tickers = list({str(t['Ticker']).strip().upper() for t in open_equity  if t.get('Ticker')})
    all_open_tickers    = list(set(open_put_tickers + open_equity_tickers))
    watchlist_tickers   = [str(w['Ticker']).strip().upper() for w in watchlist_rows if w.get('Ticker')]

    # Prioritise: open positions + all LevETF tickers + up to 12 other watchlist tickers
    levbuy_tickers  = [str(w['Ticker']).strip().upper() for w in watchlist_rows
                       if str(w.get('Category','')).strip() == 'Leveraged ETF' and w.get('Ticker')]
    other_tickers   = [t for t in watchlist_tickers if t not in levbuy_tickers]
    fetch_set       = list(set(all_open_tickers + levbuy_tickers + other_tickers[:12]))
    price_cache = {}  # ticker -> {'price', 'day_chg', 'tk'}

    for ticker in fetch_set:
        try:
            tk   = yf.Ticker(ticker)
            info = tk.fast_info
            try:   price = round(float(info.last_price), 2) if info.last_price else None
            except: price = None
            try:   prev  = round(float(info.previous_close), 2) if hasattr(info, 'previous_close') and info.previous_close else None
            except: prev = None
            day_chg = round((price - prev) / prev * 100, 2) if price and prev and prev != 0 else None
            price_cache[ticker] = {'price': price, 'day_chg': day_chg, 'tk': tk}
        except Exception as e:
            print(f"yfinance fetch error for {ticker}: {e}")
            price_cache[ticker] = {'price': None, 'day_chg': None, 'tk': None}

    # ── Portfolio Health ─────────────────────────────────────────────────────
    position_data = []
    alerts        = []
    all_news      = []

    for ticker in all_open_tickers:
        pc      = price_cache.get(ticker, {})
        price   = pc.get('price')
        day_chg = pc.get('day_chg')
        tk_obj  = pc.get('tk')

        # News for open position tickers (up to 3 headlines each)
        if tk_obj:
            try:
                for n in (tk_obj.news or [])[:3]:
                    content = n.get('content', {})
                    title   = content.get('title') or n.get('title', '')
                    url     = content.get('canonicalUrl', {}).get('url') or n.get('link', '')
                    pub_ts  = content.get('pubDate') or n.get('providerPublishTime')
                    pub = ''
                    cutoff = datetime.now() - timedelta(days=7)
                    if pub_ts:
                        try:
                            if isinstance(pub_ts, (int, float)):
                                pub_dt = datetime.fromtimestamp(pub_ts)
                            else:
                                pub_dt = datetime.fromisoformat(str(pub_ts)[:19])
                            if pub_dt < cutoff:
                                continue
                            pub = pub_dt.strftime('%b %d')
                        except: pass
                    if title:
                        all_news.append({'ticker': ticker, 'title': title, 'url': url, 'date': pub})
            except: pass

        # Put positions
        for put in [p for p in open_puts if str(p.get('Ticker', '')).strip().upper() == ticker]:
            try:
                strike    = float(put.get('Strike') or 0)
                premium   = float(put.get('Premium') or 0)
                contracts = float(put.get('Contracts') or 1)
                collateral= float(put.get('Collateral') or 0)
                expiry    = put.get('Expiry Date', '')

                days_left = None
                try:
                    exp_dt    = datetime.strptime(str(expiry)[:10], '%Y-%m-%d')
                    days_left = (exp_dt - datetime.now()).days
                except: pass

                dist_pct    = round((price - strike) / strike * 100, 1) if price and strike else None
                status_flag = 'safe'
                if price and strike:
                    if price <= strike:                               status_flag = 'itm'
                    elif dist_pct is not None and dist_pct < 5:      status_flag = 'near'
                    elif dist_pct is not None and dist_pct < 10:     status_flag = 'watch'

                position_data.append({
                    'type': 'Put', 'ticker': ticker, 'strike': strike,
                    'expiry': str(expiry)[:10], 'days_left': days_left,
                    'premium': premium, 'contracts': int(contracts),
                    'collateral': collateral, 'current_price': price,
                    'day_change_pct': day_chg, 'dist_from_strike_pct': dist_pct,
                    'max_profit': round(premium * contracts * 100, 2), 'status_flag': status_flag
                })

                if status_flag == 'itm':
                    alerts.append({'level': 'danger',  'msg': f"🚨 {ticker} PUT ${strike} is IN THE MONEY (price: ${price}). Roll to a lower strike or further expiry to avoid assignment."})
                elif status_flag == 'near' and days_left is not None and days_left <= 7:
                    alerts.append({'level': 'danger',  'msg': f"⚠️ {ticker} PUT ${strike} expires in {days_left}d — only {dist_pct}% above strike (${price}). High assignment risk — act now."})
                elif status_flag == 'near':
                    alerts.append({'level': 'warning', 'msg': f"⚠️ {ticker} PUT ${strike} — stock at ${price} is {dist_pct}% above your strike. Monitor closely."})
                elif status_flag == 'watch' and days_left is not None and days_left <= 14:
                    alerts.append({'level': 'info',    'msg': f"ℹ️ {ticker} PUT ${strike} — {days_left}d left, stock at ${price} ({dist_pct}% above strike)."})
                elif days_left is not None and days_left <= 3:
                    alerts.append({'level': 'success', 'msg': f"✅ {ticker} PUT ${strike} expires in {days_left}d at ${price} ({dist_pct}% above strike) — on track for full premium."})
            except Exception as e:
                print(f"Error processing put {ticker}: {e}")

        # Covered call positions
        for call in [c for c in open_calls if str(c.get('Ticker', '')).strip().upper() == ticker]:
            try:
                strike    = float(call.get('Strike') or 0)
                premium   = float(call.get('Premium') or 0)
                contracts = float(call.get('Contracts') or 1)
                expiry    = call.get('Expiry Date', '')
                days_left = None
                try:
                    exp_dt    = datetime.strptime(str(expiry)[:10], '%Y-%m-%d')
                    days_left = (exp_dt - datetime.now()).days
                except: pass

                # For a covered call: ITM = price >= strike (risk of shares being called away)
                # OTM = price < strike (good — on track to expire worthless)
                dist_pct    = round((strike - price) / strike * 100, 1) if price and strike else None
                status_flag = 'safe'
                if price and strike:
                    if price >= strike:                                status_flag = 'itm'
                    elif dist_pct is not None and dist_pct < 5:       status_flag = 'near'
                    elif dist_pct is not None and dist_pct < 10:      status_flag = 'watch'

                position_data.append({
                    'type': 'Call', 'ticker': ticker, 'strike': strike,
                    'expiry': str(expiry)[:10], 'days_left': days_left,
                    'premium': premium, 'contracts': int(contracts),
                    'collateral': None, 'current_price': price,
                    'day_change_pct': day_chg, 'dist_from_strike_pct': dist_pct,
                    'max_profit': round(premium * contracts * 100, 2), 'status_flag': status_flag
                })

                if status_flag == 'itm':
                    alerts.append({'level': 'danger',  'msg': f"🚨 {ticker} CALL ${strike} is IN THE MONEY (price: ${price}). Shares may be called away — consider buying back the call or rolling up/out."})
                elif status_flag == 'near' and days_left is not None and days_left <= 7:
                    alerts.append({'level': 'warning', 'msg': f"⚠️ {ticker} CALL ${strike} expires in {days_left}d — stock at ${price}, only {dist_pct}% below strike. Watch for assignment risk."})
                elif status_flag == 'near':
                    alerts.append({'level': 'info',    'msg': f"ℹ️ {ticker} CALL ${strike} — stock at ${price} is {dist_pct}% below your strike. Monitor as expiry approaches."})
                elif days_left is not None and days_left <= 3:
                    alerts.append({'level': 'success', 'msg': f"✅ {ticker} CALL ${strike} expires in {days_left}d at ${price} ({dist_pct}% below strike) — on track to expire worthless, full premium kept."})
                elif status_flag == 'safe':
                    alerts.append({'level': 'success', 'msg': f"✅ {ticker} CALL ${strike} — stock at ${price} is {dist_pct}% below strike. Looking good, theta working in your favor."})
            except Exception as e:
                print(f"Error processing call {ticker}: {e}")

        # Equity positions
        for eq in [e for e in open_equity if str(e.get('Ticker', '')).strip().upper() == ticker]:
            try:
                entry = float(eq.get('Entry Price') or 0)
                qty   = float(eq.get('Quantity')    or 0)
                unreal_pnl = round((price - entry) * qty, 2) if price and entry else None
                unreal_pct = round((price - entry) / entry * 100, 2) if price and entry and entry != 0 else None
                position_data.append({
                    'type': 'Equity', 'ticker': ticker, 'entry_price': entry,
                    'quantity': int(qty), 'current_price': price,
                    'day_change_pct': day_chg, 'unrealized_pnl': unreal_pnl,
                    'unrealized_pct': unreal_pct, 'status_flag': 'safe'
                })
                if unreal_pct is not None and unreal_pct < -8:
                    alerts.append({'level': 'warning', 'msg': f"⚠️ {ticker} is down {abs(unreal_pct):.1f}% (entry ${entry}, now ${price}). Review your stop-loss level."})
            except: pass

    # ── Opportunity Scanner ──────────────────────────────────────────────────
    total_cap       = float(settings.get('Total Capital', 103264))
    collateral_used = sum(float(t.get('Collateral') or 0) for t in options if str(t.get('Status', '')).strip() == 'Open')
    etf_capital     = sum(float(t.get('Entry Price') or 0) * float(t.get('Quantity') or 0) for t in (etfs + stocks) if str(t.get('Status', '')).strip() == 'Open')
    cash_available  = max(0.0, total_cap - collateral_used - etf_capital)

    opportunities = _scan_opportunities(watchlist_tickers, all_open_tickers, price_cache, cash_available, watchlist_rows)
    daily_plan    = _build_daily_plan(opportunities, position_data, cash_available)
    event_risk    = _fetch_event_risk(fetch_set, price_cache)

    # ── AI Brief (learning corner + market commentary) ──────────────────────
    ai_commentary, learning = _generate_ai_brief(
        position_data, alerts, all_news, cash_available, opportunities
    )

    suggestions = _generate_suggestions(position_data, alerts)

    return jsonify({
        'portfolio_health': {'positions': position_data, 'alerts': alerts},
        'opportunities':    opportunities,
        'daily_plan':       daily_plan,
        'event_risk':       event_risk,
        'learning':         learning,
        'ai_commentary':    ai_commentary,
        'market_pulse':     {'news': all_news[:15]},
        # Backward-compat keys
        'positions':   position_data,
        'alerts':      alerts,
        'news':        all_news[:15],
        'suggestions': suggestions,
        'generated_at': datetime.now().strftime('%b %d, %Y %I:%M %p')
    })


def _scan_opportunities(watchlist_tickers, open_tickers, price_cache, cash_available, watchlist_rows=None):
    """Score watchlist tickers; recommend CSP, credit spread, or LevETF Buy based on category and capital."""
    open_set = set(open_tickers)

    # Build a category lookup from watchlist_rows
    category_map = {}
    if watchlist_rows:
        for row in watchlist_rows:
            t = str(row.get('Ticker') or '').strip().upper()
            c = str(row.get('Category') or '').strip()
            if t:
                category_map[t] = c

    options_results = []
    levbuy_results  = []

    def spread_width_for(price):
        if price < 50:   return 2.5
        if price < 150:  return 5.0
        if price < 300:  return 10.0
        return 15.0

    for ticker in watchlist_tickers:
        if ticker in open_set:
            continue

        pc      = price_cache.get(ticker, {})
        price   = pc.get('price')
        day_chg = pc.get('day_chg')
        category = category_map.get(ticker, '')

        if not price or price < 1:
            continue

        # ── Leveraged ETF: short-term dip-buy ────────────────────────────────
        if category == 'Leveraged ETF':
            # Size: 10% of available cash, hard cap at $2,000
            budget        = min(cash_available * 0.10, 2000.0)
            shares        = int(budget // price) if price > 0 else 0
            if shares < 1:
                continue

            target_price  = round(price * 1.06, 2)   # +6% realistic target
            stop_price    = round(price * 0.96, 2)   # -4% hard stop loss
            capital_needed = round(shares * price, 2)
            est_gain      = round(shares * (target_price - price), 2)
            max_loss      = round(shares * (price - stop_price), 2)

            # Entry scoring: favour small pullbacks (buy the dip), not chasing runs
            if day_chg is not None and -3 <= day_chg <= -0.5:
                score          = 'good'
                condition_note = (f'Down {abs(day_chg):.1f}% today — healthy pullback, good dip-buy entry. '
                                  f'Exit at ${target_price} (+6%) or cut at ${stop_price} (-4%).')
            elif day_chg is not None and -0.5 < day_chg <= 1.5:
                score          = 'watch'
                condition_note = (f'Flat/slightly up today — neutral entry. Wait for a small pullback toward '
                                  f'${round(price * 0.98, 2)} for a better risk/reward.')
            elif day_chg is not None and day_chg > 1.5:
                score          = 'caution'
                condition_note = (f'Up {day_chg:.1f}% today — avoid chasing. Let it pull back before entering. '
                                  f'A better entry may come tomorrow.')
            else:
                score          = 'caution'
                condition_note = (f'Down {abs(day_chg or 0):.1f}% today — too sharp a drop. '
                                  f'Wait for stabilization; a falling leveraged ETF can keep falling.')

            action = (f'Buy {shares:,} shares @ ${price} — '
                      f'target ${target_price} (+6%) · stop ${stop_price} (-4%) · '
                      f'hold 1–3 days · ${capital_needed:,.0f} capital')

            levbuy_results.append({
                'ticker':           ticker,
                'price':            price,
                'day_change_pct':   day_chg,
                'score':            score,
                'strategy':         'LevETF Buy',
                'short_strike':     None,
                'long_strike':      None,
                'shares':           shares,
                'target_price':     target_price,
                'stop_price':       stop_price,
                'capital_needed':   capital_needed,
                'total_collateral': capital_needed,
                'est_premium':      None,
                'est_gain':         est_gain,
                'max_loss':         max_loss,
                'premium_pct':      round(est_gain / capital_needed * 100, 2) if capital_needed else None,
                'condition_note':   condition_note,
                'action':           action,
            })
            continue

        # ── Options plays (CSP or Spread) for non-LevETF tickers ─────────────
        if price < 5:
            continue

        score          = 'good'
        condition_note = 'Stable — good conditions for selling.'
        if day_chg is not None:
            if day_chg < -5:
                score          = 'caution'
                condition_note = f'Down {abs(day_chg):.1f}% today — wait for stabilization before entering.'
            elif day_chg < -2:
                score          = 'watch'
                condition_note = f'Down {abs(day_chg):.1f}% today — bearish momentum. Use a wider OTM strike if you trade.'
            elif day_chg > 5:
                score          = 'watch'
                condition_note = f'Up {day_chg:.1f}% today — elevated IV may add premium, but verify the catalyst first.'
            elif -1 <= day_chg <= 1:
                score          = 'good'
                condition_note = 'Low volatility day — ideal conditions for entering a position.'

        short_strike            = round(price * 0.91, 1)
        csp_budget              = min(cash_available, 25000)
        spread_budget           = min(cash_available, 5000)
        collateral_per_contract = int(short_strike * 100)

        if collateral_per_contract <= csp_budget:
            strategy         = 'CSP'
            total_collateral = collateral_per_contract
            long_strike      = None
            est_premium      = int(round(price * 0.012 * 100, 0))
            premium_pct      = round(est_premium / total_collateral * 100, 2)
            action = (f'1 contract · ${short_strike} put — '
                      f'est. ~${est_premium:,} credit · '
                      f'${total_collateral:,} collateral')
        else:
            width                 = spread_width_for(price)
            long_strike           = round(short_strike - width, 1)
            collateral_per_spread = int(width * 100)

            if collateral_per_spread > spread_budget or cash_available < 2000:
                continue

            strategy         = 'Spread'
            total_collateral = collateral_per_spread
            est_premium      = int(round(width * 0.30 * 100, 0))
            premium_pct      = round(est_premium / total_collateral * 100, 2)
            action = (f'1 spread · ${short_strike}/{long_strike} '
                      f'(${width:.0f}-wide) — '
                      f'est. ~${est_premium:,} credit · '
                      f'${total_collateral:,} max risk')

        options_results.append({
            'ticker':           ticker,
            'price':            price,
            'day_change_pct':   day_chg,
            'score':            score,
            'strategy':         strategy,
            'short_strike':     short_strike,
            'long_strike':      long_strike,
            'shares':           None,
            'target_price':     None,
            'capital_needed':   None,
            'total_collateral': total_collateral,
            'est_premium':      est_premium,
            'est_gain':         None,
            'premium_pct':      premium_pct,
            'condition_note':   condition_note,
            'action':           action,
        })

    order = {'good': 0, 'watch': 1, 'caution': 2}
    options_results.sort(key=lambda x: order.get(x['score'], 3))
    levbuy_results.sort(key=lambda x: order.get(x['score'], 3))

    # Return up to 8 options plays + all levbuy results (interleaved at end)
    return options_results[:8] + levbuy_results


def _build_daily_plan(opportunities, position_data, cash_available):
    """Pick top 1–3 trade ideas with a balanced mix: up to 2 options plays + 1 LevETF Buy."""
    options_plays = [o for o in opportunities if o['strategy'] in ('CSP', 'Spread')]
    levbuy_plays  = [o for o in opportunities if o['strategy'] == 'LevETF Buy']

    # Sort each group: good first, then watch, then caution
    order = {'good': 0, 'watch': 1, 'caution': 2}
    options_plays.sort(key=lambda x: order.get(x['score'], 3))
    levbuy_plays.sort(key=lambda x: order.get(x['score'], 3))

    # Build balanced mix: up to 2 best options plays + best LevETF Buy
    top_trades = options_plays[:2] + levbuy_plays[:1]
    # If no levbuy available, fill with a 3rd options play
    if not levbuy_plays:
        top_trades = options_plays[:3]

    freeing_soon = [
        p for p in position_data
        if p.get('type') == 'Put'
        and isinstance(p.get('days_left'), int)
        and 0 <= p['days_left'] <= 14
    ]
    freeing_capital = sum(float(p.get('collateral', 0)) for p in freeing_soon)

    return {
        'cash_available':  round(cash_available, 2),
        'top_trades':      top_trades,
        'freeing_soon':    freeing_soon,
        'freeing_capital': round(freeing_capital, 2),
    }


def _generate_ai_brief(position_data, alerts, all_news, cash_available, opportunities):
    """Call Claude once with full portfolio context; return (ai_commentary, learning).
    Falls back to static defaults if API key missing or call fails."""
    import os, json as _json

    fallback_learning = {
        'topic':   '🎯 Delta — Choosing the Right Strike',
        'why_now': 'A good time to sharpen your entry strategy for the next trade.',
        'concept': "Delta approximates the probability of assignment. A 0.20 delta put has roughly a 20% chance of finishing ITM by expiry. Lower delta = safer but less premium.",
        'how_to':  [
            "20–25 delta: income seller's sweet spot — solid premium, low assignment risk",
            "30–40 delta: higher premium, higher risk — use when you're bullish on the underlying",
            "10–15 delta: very safe but minimal premium — not worth tying up the collateral",
            "On Robinhood Options Chain: look for the Δ column next to each strike price"
        ],
        'rule': "📌 Start with 20-delta puts until you're comfortable. Consistency beats chasing premium."
    }
    fallback_commentary = None

    api_key = os.environ.get('ANTHROPIC_API_KEY', '').strip()
    if not api_key:
        return fallback_commentary, fallback_learning

    try:
        import anthropic
    except ImportError:
        return fallback_commentary, fallback_learning

    today = datetime.now().strftime('%B %d, %Y')

    # Daily rotating curriculum — cycles every 15 days so the topic is always fresh
    LEARNING_CURRICULUM = [
        "Theta Decay (Time Value) — how options lose value as expiration approaches",
        "Delta — choosing the right strike and understanding assignment probability",
        "IV Rank & IV Percentile — selling when volatility is elevated",
        "The 50% Profit Rule — closing early to free collateral and reduce risk",
        "The 21 DTE Rule — why to close or roll with 21 days left",
        "Rolling Puts — how to extend a trade and avoid assignment",
        "Assignment — what actually happens and how to manage it calmly",
        "The Wheel Strategy — cash-secured puts into covered calls cycle",
        "Collateral Management — how much capital to allocate per position",
        "Covered Calls — generating income on shares you already own",
        "Strike Selection — balancing premium vs. safety at different deltas",
        "Earnings Risk — why to avoid selling puts into earnings events",
        "Position Sizing — the 5% rule and why it protects your capital",
        "Greeks Overview — Delta, Theta, Vega and what each means in practice",
        "Win Rate vs. P&L — why a high win rate doesn't guarantee profitability",
    ]
    day_of_year = datetime.now().timetuple().tm_yday
    assigned_topic = LEARNING_CURRICULUM[day_of_year % len(LEARNING_CURRICULUM)]

    # Summarise positions for the prompt
    pos_lines = []
    for p in position_data:
        if p['type'] == 'Put':
            pos_lines.append(
                f"  - PUT {p['ticker']} strike=${p['strike']} "
                f"current=${p.get('current_price','?')} "
                f"DTE={p.get('days_left','?')} "
                f"status={p.get('status_flag','?')} "
                f"day_chg={p.get('day_change_pct','?')}% "
                f"dist_from_strike={p.get('dist_from_strike_pct','?')}%"
            )
        elif p['type'] == 'Call':
            pos_lines.append(
                f"  - CALL {p['ticker']} strike=${p['strike']} "
                f"current=${p.get('current_price','?')} "
                f"DTE={p.get('days_left','?')} "
                f"status={p.get('status_flag','?')} "
                f"day_chg={p.get('day_change_pct','?')}%"
            )
        else:
            pos_lines.append(
                f"  - EQUITY {p['ticker']} entry=${p.get('entry_price','?')} "
                f"current=${p.get('current_price','?')} "
                f"unrealized={p.get('unrealized_pct','?')}% "
                f"day_chg={p.get('day_change_pct','?')}%"
            )

    alert_lines = [f"  - [{a['level'].upper()}] {a['msg']}" for a in alerts] or ["  - None"]
    news_lines  = [f"  - [{n['ticker']}] {n['title']}" for n in all_news[:10]] or ["  - No news"]
    opp_lines   = [f"  - {o['ticker']} {o['strategy']} score={o['score']}" for o in (opportunities or [])[:5]] or ["  - None"]

    positions_block = "\n".join(pos_lines) if pos_lines else "  - No open positions"
    alerts_block    = "\n".join(alert_lines)
    news_block      = "\n".join(news_lines)
    opps_block      = "\n".join(opp_lines)

    prompt = (
        "You are a sharp, honest financial coach for an intelligent beginner learning options income trading "
        "(cash-secured puts, covered calls). Today is " + today + ".\n\n"
        "TODAY'S ASSIGNED LEARNING TOPIC: " + assigned_topic + "\n"
        "You MUST use this topic for the learning section. Contextualize it using the user's actual positions.\n\n"
        "Here is the user's live portfolio state:\n\n"
        "OPEN POSITIONS:\n" + positions_block + "\n\n"
        "ACTIVE ALERTS:\n" + alerts_block + "\n\n"
        "AVAILABLE CASH: $" + f"{cash_available:,.0f}" + "\n\n"
        "TOP OPPORTUNITIES FROM WATCHLIST:\n" + opps_block + "\n\n"
        "RECENT NEWS FOR THEIR HOLDINGS:\n" + news_block + "\n\n"
        "Your job: return ONLY valid JSON (no markdown, no explanation) with exactly this structure:\n"
        "{\n"
        '  "commentary": {\n'
        '    "what_moved": "1-2 sentences: what happened in markets today relevant to their holdings. Name actual tickers.",\n'
        '    "portfolio_impact": "2-3 sentences: what moves mean for open positions. Reference ticker names, strikes, DTE. Be concrete.",\n'
        '    "watch_for": "1-2 sentences: one specific thing to watch or action in the next few days."\n'
        "  },\n"
        '  "learning": {\n'
        '    "topic": "Short title with emoji — most relevant concept to current portfolio state",\n'
        '    "why_now": "1 sentence: why this concept applies right now — reference actual ticker/strike",\n'
        '    "concept": "2-3 sentences: explain the concept using their actual position as the example.",\n'
        '    "how_to": ["Step 1 using actual Robinhood account and real ticker/strike", "Step 2", "Step 3", "Step 4"],\n'
        '    "rule": "One memorable golden rule, 1 sentence."\n'
        "  }\n"
        "}\n\n"
        "Rules:\n"
        "- Use the user's real tickers and numbers throughout\n"
        "- If no positions exist, focus on cash deployment and a foundational learning topic\n"
        "- Keep each field concise\n"
        "- Do not hedge excessively\n"
        "- Return ONLY the JSON object, nothing else"
    )

    try:
        client   = anthropic.Anthropic(api_key=api_key)
        response = client.messages.create(
            model='claude-sonnet-4-6',
            max_tokens=900,
            messages=[{'role': 'user', 'content': prompt}]
        )
        raw = response.content[0].text.strip()
        if raw.startswith('```'):
            raw = raw.split('```')[1]
            if raw.startswith('json'):
                raw = raw[4:]
        parsed     = _json.loads(raw.strip())
        commentary = parsed.get('commentary', None)
        learning   = parsed.get('learning', fallback_learning)
        return commentary, learning
    except Exception as e:
        print(f"[AI Brief] Claude call failed: {e}")
        return fallback_commentary, fallback_learning



def _generate_suggestions(positions, alerts):
    """Backward-compat suggestions list (also used in brief response)."""
    tips       = []
    itm_count  = sum(1 for p in positions if p.get('status_flag') == 'itm')
    near_count = sum(1 for p in positions if p.get('status_flag') in ('near', 'watch'))
    expiring   = [p for p in positions if p.get('type') == 'Put' and isinstance(p.get('days_left'), int) and p['days_left'] <= 5]
    safe_puts  = [p for p in positions if p.get('type') == 'Put' and p.get('status_flag') == 'safe' and isinstance(p.get('days_left'), int) and p['days_left'] > 21]

    if itm_count:  tips.append(f"🔴 {itm_count} put(s) in the money — roll to a lower strike or further expiry.")
    if near_count: tips.append(f"🟡 {near_count} position(s) within 10% of strike — consider the 50% profit rule.")
    if expiring:
        tks = ', '.join(set(p['ticker'] for p in expiring))
        tips.append(f"⏰ {len(expiring)} put(s) expiring ≤5 days ({tks}) — monitor and act if near ITM.")
    if safe_puts:
        tks = ', '.join(set(p['ticker'] for p in safe_puts))
        tips.append(f"💡 {tks} — 21+ days left and safe. Close at 50% profit to redeploy capital.")
    if not positions:
        tips.append("📋 No open positions. Add your trades to start receiving personalized alerts.")
    if not tips:
        tips.append("✅ All positions healthy. Watch for 50% profit opportunities to free up collateral.")
    tips.append("📌 Target 30–45 DTE puts at 20–30 delta. Close at 50% profit or 21 DTE — whichever comes first.")
    return tips


# ── NL Trade Parser ──────────────────────────────────────────────────────────

@app.route('/api/parse-trade', methods=['POST'])
def parse_trade():
    import os
    api_key = os.environ.get('ANTHROPIC_API_KEY', '').strip()
    if not api_key:
        return jsonify({'error': 'ANTHROPIC_API_KEY environment variable is not set.'}), 500

    try:
        import anthropic
    except ImportError:
        return jsonify({'error': 'anthropic package not installed.'}), 500

    data = request.json or {}
    text = (data.get('text') or '').strip()
    if not text:
        return jsonify({'error': 'No trade text provided'}), 400

    today = datetime.now().strftime('%Y-%m-%d')
    current_year = datetime.now().year

    prompt = f"""Extract a trade from the following natural language description and return ONLY valid JSON.

Today's date: {today}

Trade description: "{text}"

Rules:
- trade_type must be one of: "Put", "Call", "ETF"
- ticker: uppercase stock/ETF symbol
- trade_date: use today ({today}) if not specified, format YYYY-MM-DD
- For Put/Call options:
  - strike: numeric strike price (float)
  - expiry: expiry date as YYYY-MM-DD (if month+day given without year, use {current_year} or next occurrence)
  - premium: credit received per share (float, e.g. $1.00 credit = 1.0)
  - contracts: number of contracts (integer)
  - collateral: strike * contracts * 100 (auto-calculated, but use any value explicitly stated)
  - close_premium: null (this is a new open trade)
  - status: "Open"
- For ETF trades:
  - entry_price: price per share (float)
  - quantity: number of shares (integer)
  - status: "Open"
- notes: any extra context from the description, or ""
- missing_fields: list any fields you're uncertain about or that were not mentioned

Return JSON only, no explanation. Example for a put:
{{"trade_type":"Put","ticker":"METU","strike":24.0,"expiry":"2025-05-01","premium":1.0,"contracts":10,"collateral":24000.0,"status":"Open","trade_date":"{today}","notes":"","missing_fields":[]}}

Example for an ETF:
{{"trade_type":"ETF","ticker":"TQQQ","entry_price":52.5,"quantity":50,"status":"Open","trade_date":"{today}","notes":"","missing_fields":[]}}
"""

    client = anthropic.Anthropic(api_key=api_key)
    try:
        response = client.messages.create(
            model='claude-sonnet-4-6',
            max_tokens=500,
            messages=[{'role': 'user', 'content': prompt}]
        )
        raw = response.content[0].text.strip()
        # Strip markdown code fences if present
        if raw.startswith('```'):
            raw = raw.split('```')[1]
            if raw.startswith('json'):
                raw = raw[4:]
        import json as _json
        parsed = _json.loads(raw.strip())
        return jsonify({'parsed': parsed})
    except Exception as e:
        return jsonify({'error': f'Parse error: {str(e)}'}), 500


@app.route('/api/log-trade', methods=['POST'])
def log_trade():
    data       = request.json or {}
    trade_type = data.get('trade_type', '')
    today      = datetime.now().strftime('%Y-%m-%d')

    if trade_type in ('Put', 'Call'):
        row = {
            'Trade Date':    data.get('trade_date') or today,
            'Ticker':        (data.get('ticker') or '').upper(),
            'Type':          trade_type,
            'Expiry Date':   data.get('expiry') or '',
            'Strike':        data.get('strike'),
            'Premium':       data.get('premium'),
            'Contracts':     data.get('contracts'),
            'Collateral':    data.get('collateral'),
            'Status':        'Open',
            'Close Date':    None,
            'Close Premium': None,
            'P&L':           None,
            'Notes':         data.get('notes') or '',
        }
        row['ID'] = get_next_id('Options')
        write_row('Options', row, OPTION_COLS)
        return jsonify({'status': 'ok', 'sheet': 'Options', 'id': row['ID']})

    elif trade_type == 'ETF':
        row = {
            'Trade Date':  data.get('trade_date') or today,
            'Ticker':      (data.get('ticker') or '').upper(),
            'Entry Price': data.get('entry_price'),
            'Quantity':    data.get('quantity'),
            'Exit Date':   None,
            'Exit Price':  None,
            'Status':      'Open',
            'P&L':         None,
            'Notes':       data.get('notes') or '',
        }
        row['ID'] = get_next_id('ETFs')
        write_row('ETFs', row, ETF_COLS)
        return jsonify({'status': 'ok', 'sheet': 'ETFs', 'id': row['ID']})

    else:
        return jsonify({'error': f'Unknown trade_type: {trade_type}'}), 400


# ── AI Chat ──────────────────────────────────────────────────────────────────

def _build_portfolio_context():
    """Build a compact portfolio snapshot for the Claude system prompt."""
    settings = get_settings()
    options  = read_sheet('Options')
    etfs     = read_sheet('ETFs')
    stocks   = read_sheet('Stocks')

    total_cap = float(settings.get('Total Capital', 100000))
    goal_min  = float(settings.get('Monthly Goal Min', 3000))
    goal_max  = float(settings.get('Monthly Goal Max', 4000))

    open_options = [t for t in options if str(t.get('Status', '')).strip() == 'Open']
    open_equity  = [t for t in (etfs + stocks) if str(t.get('Status', '')).strip() == 'Open']

    collateral_used = sum(float(t.get('Collateral') or 0) for t in open_options)
    etf_capital     = sum(float(t.get('Entry Price') or 0) * float(t.get('Quantity') or 0)
                         for t in open_equity)
    cash_available  = round(max(0, total_cap - collateral_used - etf_capital), 2)

    now           = datetime.now()
    current_month = now.strftime('%Y-%m')

    # Monthly P&L so far
    monthly_pnl = 0
    for t in options:
        close_date = t.get('Close Date') or t.get('Expiry Date') or ''
        if close_date and str(close_date)[:7] == current_month and t.get('Status') in ('Expired', 'Closed', 'Assigned'):
            try: monthly_pnl += float(t.get('P&L') or 0)
            except: pass
    for t in (etfs + stocks):
        close_date = t.get('Exit Date') or ''
        if close_date and str(close_date)[:7] == current_month and t.get('Status') == 'Closed':
            try: monthly_pnl += float(t.get('P&L') or 0)
            except: pass
    monthly_pnl = round(monthly_pnl, 2)

    lines = [
        f"Today: {now.strftime('%Y-%m-%d')}",
        f"Total Capital: ${total_cap:,.0f}",
        f"Collateral Deployed: ${collateral_used:,.0f} ({round(collateral_used/total_cap*100,1) if total_cap else 0}%)",
        f"ETF/Stock Capital: ${etf_capital:,.0f}",
        f"Cash Available: ${cash_available:,.0f}",
        f"Monthly Goal: ${goal_min:,.0f}–${goal_max:,.0f} | Collected So Far ({current_month}): ${monthly_pnl:,.2f}",
        "",
        "=== OPEN OPTIONS POSITIONS ===",
    ]

    if open_options:
        for t in open_options:
            expiry    = str(t.get('Expiry Date', ''))[:10]
            days_left = ''
            try:
                exp_dt    = datetime.strptime(expiry, '%Y-%m-%d')
                days_left = f" | {(exp_dt - now).days}d left"
            except: pass
            opt_type = str(t.get('Type', 'Put')).strip()
            lines.append(
                f"  {t.get('Ticker')} {opt_type} ${t.get('Strike')} exp {expiry}{days_left} "
                f"| {t.get('Contracts')} contract(s) | premium ${t.get('Premium')} "
                f"| collateral ${t.get('Collateral')}"
            )
    else:
        lines.append("  (none)")

    lines += ["", "=== OPEN ETF/STOCK POSITIONS ==="]
    if open_equity:
        for t in open_equity:
            lines.append(
                f"  {t.get('Ticker')} | {t.get('Quantity')} shares @ ${t.get('Entry Price')}"
            )
    else:
        lines.append("  (none)")

    # All-time P&L + closed trades this month
    all_pnl = 0
    for t in options:
        if t.get('Status') in ('Expired', 'Closed', 'Assigned'):
            try: all_pnl += float(t.get('P&L') or 0)
            except: pass
    for t in (etfs + stocks):
        if t.get('Status') == 'Closed':
            try: all_pnl += float(t.get('P&L') or 0)
            except: pass

    lines += ["", f"All-Time P&L: ${round(all_pnl, 2):,.2f}"]

    return "\n".join(lines)


@app.route('/api/chat', methods=['POST'])
def chat():
    import os
    api_key = os.environ.get('ANTHROPIC_API_KEY', '').strip()
    if not api_key:
        return jsonify({'error': 'ANTHROPIC_API_KEY environment variable is not set. '
                                 'Set it before starting the server and restart.'}), 500

    try:
        import anthropic
    except ImportError:
        return jsonify({'error': 'anthropic package not installed. Run: pip install anthropic --break-system-packages'}), 500

    data    = request.json or {}
    message = (data.get('message') or '').strip()
    history = data.get('history') or []   # [{role, content}, ...]

    if not message:
        return jsonify({'error': 'No message provided'}), 400

    portfolio_ctx = _build_portfolio_context()

    system_prompt = f"""You are an investment assistant for a personal options and ETF trading portfolio.
You have access to the user's live portfolio data shown below. Answer questions concisely and accurately.
Be direct and specific — reference actual tickers, strikes, and numbers from the portfolio when relevant.
When asked for trade suggestions, be practical and factor in available capital and current positions.
Never fabricate data not present in the portfolio snapshot.

--- PORTFOLIO SNAPSHOT ---
{portfolio_ctx}
--- END SNAPSHOT ---

The user trades cash-secured puts, covered calls, and short-term leveraged ETF swings.
Their goal is monthly income of ${{}}.
"""

    client = anthropic.Anthropic(api_key=api_key)

    # Build message list: history + new user message
    messages = []
    for h in history[-10:]:   # keep last 10 turns for context
        role    = h.get('role')
        content = h.get('content', '')
        if role in ('user', 'assistant') and content:
            messages.append({'role': role, 'content': content})
    messages.append({'role': 'user', 'content': message})

    try:
        response = client.messages.create(
            model='claude-sonnet-4-6',
            max_tokens=2000,
            system=system_prompt,
            messages=messages,
        )
        reply = response.content[0].text
        return jsonify({'reply': reply})
    except Exception as e:
        return jsonify({'error': f'Claude API error: {str(e)}'}), 500


if __name__ == '__main__':
    init_excel()
migrate_excel()

def migrate_excel():
    """Add any missing sheets to existing workbook."""
    if not os.path.exists(EXCEL_FILE):
        return
    wb = openpyxl.load_workbook(EXCEL_FILE)
    changed = False
    if 'Withdrawals' not in wb.sheetnames:
        ws_w = wb.create_sheet('Withdrawals')
        ws_w.append(WITHDRAWAL_COLS)
        style_sheet(ws_w, {'ID': 6, 'Date': 13, 'Month': 12, 'Amount': 12, 'Notes': 30})
        changed = True
    if changed:
        wb.save(EXCEL_FILE)
        print("[migrate] Added missing sheets to workbook.")

def read_withdrawals():
    rows = read_sheet('Withdrawals')
    return rows

def get_next_withdrawal_id():
    rows = read_withdrawals()
    if not rows:
        return 1
    return max(int(r.get('ID') or 0) for r in rows) + 1

    print("\n" + "="*50)
    print("  Investment Tracker is running!")
    print("  Open your browser to: http://localhost:5050")
    print("="*50 + "\n")
    app.run(debug=False, port=5050)
