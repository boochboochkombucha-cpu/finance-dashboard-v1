#!/usr/bin/env python3
"""
BoochBooch Kombucha Finance Dashboard Generator

Reads data from the sales spreadsheet and expenses master, then generates:
1. Obsidian markdown dashboard
2. Light-themed HTML dashboard
3. JSON data file for interactive dashboard

Usage: python3 /Users/jarredhanzooi/.hermes/scripts/boochbooch_dashboard.py
"""

import openpyxl
import json
from datetime import datetime
from pathlib import Path
from collections import defaultdict

# === FILE PATHS ===
SALES_SPREADSHEET = Path("/Users/jarredhanzooi/Desktop/BoochBooch Kombucha/Finance summary/sales spreadsheet.xlsx")
EXPENSES_MASTER = Path("/Users/jarredhanzooi/Desktop/BoochBooch Kombucha/Finance summary/BoochBooch Expenses/BoochBooch_Expenses_Master.xlsx")
OBSIDIAN_DASHBOARD = Path("/Users/jarredhanzooi/Documents/Obsidian Vault/BoochBooch/Finances/Dashboard.md")
HTML_DASHBOARD = Path("/Users/jarredhanzooi/Documents/Obsidian Vault/BoochBooch/Finances/Dashboard.html")
JSON_DATA = Path("/Users/jarredhanzooi/Documents/Obsidian Vault/BoochBooch/Finances/dashboard_data.json")
INTERACTIVE_DASHBOARD = Path("/Users/jarredhanzooi/Documents/Obsidian Vault/BoochBooch/Finances/Dashboard_Interactive.html")


def safe_float(val, default=0.0):
    """Convert value to float, handling None, strings, errors."""
    if val is None:
        return default
    if isinstance(val, (int, float)):
        return float(val)
    if isinstance(val, str):
        # Handle currency strings like "RM 23,622.12"
        cleaned = val.replace('RM', '').replace(',', '').strip()
        try:
            return float(cleaned)
        except ValueError:
            return default
    return default


def safe_int(val, default=0):
    """Convert value to int, handling None and strings."""
    return int(safe_float(val, default))


def normalize_client_name(name):
    """Normalize client names for comparison (handle inconsistent naming)."""
    if not name:
        return ""
    return name.strip().lower()


def normalize_status(status):
    """Normalize payment status (handle typos like PEDNING)."""
    if not status:
        return "UNKNOWN"
    s = str(status).strip().upper()
    if s in ("PEDNING", "PENDING"):
        return "PENDING"
    if s == "PAID":
        return "PAID"
    if s == "PARTIAL":
        return "PARTIAL"
    return s


def read_sales_data():
    """Read all sales data from the spreadsheet."""
    data = {
        'invoices': [],
        'monthly_summary': [],
        'client_analysis': [],
        'yearly_totals': {},
        'errors': []
    }

    if not SALES_SPREADSHEET.exists():
        data['errors'].append(f"Sales spreadsheet not found: {SALES_SPREADSHEET}")
        return data

    try:
        wb = openpyxl.load_workbook(SALES_SPREADSHEET, data_only=True)
    except Exception as e:
        data['errors'].append(f"Failed to open sales spreadsheet: {e}")
        return data

    # === Read Master Sales Log ===
    try:
        ws = wb['Master Sales Log']
        for row in ws.iter_rows(min_row=2, values_only=True):
            if row[0] is None:  # No invoice number
                continue
            invoice = {
                'invoice_num': str(row[0]) if row[0] else '',
                'date': row[1] if isinstance(row[1], datetime) else None,
                'client': str(row[2]).strip() if row[2] else '',
                'product': str(row[3]) if row[3] else '',
                'qty': safe_int(row[4]),
                'unit_price': safe_float(row[5]),
                'total': safe_float(row[6]),
                'payment_terms': str(row[7]) if row[7] else '',
                'due_date': row[8] if isinstance(row[8], datetime) else None,
                'payment_status': normalize_status(row[9]),
                'payment_date': row[10] if isinstance(row[10], datetime) else None,
                'amount_paid': safe_float(row[11]),
                'balance': safe_float(row[12]),
            }
            data['invoices'].append(invoice)
    except Exception as e:
        data['errors'].append(f"Error reading Master Sales Log: {e}")

    # === Read Monthly Summary ===
    try:
        ws = wb['Monthly  summary ']  # Note: spaces in sheet name
        for row in ws.iter_rows(min_row=4, max_row=20, values_only=True):
            year = row[0]
            month = row[1]
            if year is None or month is None or (isinstance(month, str) and month.strip() == ''):
                continue
            # Skip rows with 0 sales (placeholder rows)
            total_sales = safe_float(row[2])
            if total_sales == 0 and year is None:
                continue

            monthly = {
                'year': safe_int(year),
                'month': str(month).strip() if month else '',
                'total_sales': total_sales,
                'cash_sales': safe_float(row[3]),
                'credit_sales': safe_float(row[4]),
                'total_collected': safe_float(row[5]),
                'pending': safe_float(row[6]),
                'collection_pct': safe_float(row[7]),
            }
            # Only add if has actual data
            if monthly['total_sales'] > 0 or monthly['pending'] > 0:
                data['monthly_summary'].append(monthly)
    except Exception as e:
        data['errors'].append(f"Error reading Monthly Summary: {e}")

    # === Read Client Analysis ===
    try:
        ws = wb['client analysis']
        for row in ws.iter_rows(min_row=4, max_row=100, values_only=True):
            if row[0] is None:
                continue
            client = {
                'name': str(row[0]).strip() if row[0] else '',
                'ytd_sales': safe_float(row[1]),
                'ytd_collected': safe_float(row[2]),
                'outstanding': safe_float(row[3]),
                'avg_payment_days': safe_float(row[4]),
                'credit_limit': safe_float(row[5]) if row[5] else None,
                'status': str(row[6]).strip().upper() if row[6] else 'UNKNOWN',
            }
            if client['name']:
                data['client_analysis'].append(client)
    except Exception as e:
        data['errors'].append(f"Error reading Client Analysis: {e}")

    # === Read Yearly Dashboard ===
    try:
        ws = wb['yearly dashboard']
        for row in ws.iter_rows(min_row=2, max_row=10, values_only=True):
            if row[0] is None:
                continue
            label = str(row[0]).strip()
            value = row[1]
            if 'Total Sales' in label:
                data['yearly_totals']['total_sales'] = safe_float(value)
            elif 'Total Collected' in label:
                data['yearly_totals']['total_collected'] = safe_float(value)
            elif 'Outstanding' in label:
                data['yearly_totals']['outstanding'] = safe_float(value)
            elif 'Collection Rate' in label:
                if isinstance(value, str) and '%' in value:
                    data['yearly_totals']['collection_rate'] = safe_float(value.replace('%', '')) / 100
                else:
                    data['yearly_totals']['collection_rate'] = safe_float(value)
    except Exception as e:
        data['errors'].append(f"Error reading Yearly Dashboard: {e}")

    wb.close()
    return data


def read_expenses_data():
    """Read expenses data from the expenses master."""
    data = {
        'expenses': [],
        'summary': {},
        'by_category': defaultdict(float),
        'monthly': [],
        'errors': []
    }

    if not EXPENSES_MASTER.exists():
        data['errors'].append(f"Expenses master not found: {EXPENSES_MASTER}")
        return data

    try:
        wb = openpyxl.load_workbook(EXPENSES_MASTER, data_only=True)
    except Exception as e:
        data['errors'].append(f"Failed to open expenses master: {e}")
        return data

    # === Read Expenses Sheet ===
    try:
        ws = wb['Expenses']
        for row in ws.iter_rows(min_row=5, max_row=100, values_only=True):
            if row[0] is None:  # No ID
                continue
            expense = {
                'id': str(row[0]),
                'date': str(row[1]) if row[1] else '',
                'vendor': str(row[2]) if row[2] else '',
                'description': str(row[3]) if row[3] else '',
                'category': str(row[4]) if row[4] else '',
                'subcategory': str(row[5]) if row[5] else '',
                'amount': safe_float(row[6]),
                'payment_method': str(row[7]) if row[7] else '',
            }
            data['expenses'].append(expense)
            if expense['category']:
                data['by_category'][expense['category']] += expense['amount']
    except Exception as e:
        data['errors'].append(f"Error reading Expenses: {e}")

    # === Read Summary Sheet ===
    try:
        ws = wb['Summary']
        for row in ws.iter_rows(min_row=4, max_row=7, values_only=True):
            if row[0] is None:
                continue
            label = str(row[0]).strip()
            value = row[1]
            if 'Total Expenses' in label:
                data['summary']['total_expenses'] = safe_float(value)
            elif 'Total Transactions' in label:
                data['summary']['total_transactions'] = safe_int(value)
            elif 'Avg Transaction' in label:
                data['summary']['avg_transaction'] = safe_float(value)

        # Read monthly breakdown
        for row in ws.iter_rows(min_row=10, max_row=25, values_only=True):
            if row[0] is None:
                continue
            month_data = {
                'month': str(row[0]),
                'total_spent': safe_float(row[1]),
                'transactions': safe_int(row[2]),
                'avg_per_txn': safe_float(row[3]),
            }
            if month_data['total_spent'] > 0:
                data['monthly'].append(month_data)
    except Exception as e:
        data['errors'].append(f"Error reading Summary: {e}")

    wb.close()
    return data


def compute_metrics(sales_data, expenses_data):
    """Compute all dashboard metrics from raw data."""
    metrics = {
        'all_time_revenue': 0,
        'all_time_collected': 0,
        'all_time_outstanding': 0,
        'collection_rate': 0,
        'total_invoices': len(sales_data['invoices']),
        'unique_clients': set(),
        'monthly_revenue': [],
        'outstanding_by_client': {},
        'client_health': {'GOOD': 0, 'WATCH': 0, 'RISK': 0},
        'client_health_list': {'GOOD': [], 'WATCH': [], 'RISK': []},
        'current_month_sales': 0,
        'expenses_total': 0,
        'expenses_by_category': {},
    }

    # Use yearly totals from spreadsheet if available
    if sales_data['yearly_totals']:
        metrics['all_time_revenue'] = sales_data['yearly_totals'].get('total_sales', 0)
        metrics['all_time_collected'] = sales_data['yearly_totals'].get('total_collected', 0)
        metrics['all_time_outstanding'] = sales_data['yearly_totals'].get('outstanding', 0)
        metrics['collection_rate'] = sales_data['yearly_totals'].get('collection_rate', 0)

    # Get unique clients from invoices
    for inv in sales_data['invoices']:
        if inv['client']:
            metrics['unique_clients'].add(normalize_client_name(inv['client']))

    # Monthly revenue from monthly summary
    month_order = ['January', 'February', 'March', 'April', 'May', 'June',
                   'July', 'August', 'September', 'October', 'November', 'December']
    month_abbrev = {'January': 'Jan', 'February': 'Feb', 'March': 'Mar', 'April': 'Apr',
                    'May': 'May', 'June': 'Jun', 'July': 'Jul', 'August': 'Aug',
                    'September': 'Sep', 'October': 'Oct', 'November': 'Nov', 'December': 'Dec'}

    for m in sales_data['monthly_summary']:
        # Filter out the erroneous December 2026 row (appears to be a duplicate)
        if m['year'] == 2026 and m['month'] == 'December' and m['total_sales'] < 1000:
            continue
        metrics['monthly_revenue'].append({
            'year': m['year'],
            'month': m['month'],
            'month_abbrev': month_abbrev.get(m['month'], m['month'][:3]),
            'sales': m['total_sales'],
            'collected': m['total_collected'],
            'pending': m['pending'],
            'collection_pct': m['collection_pct'],
        })

    # Sort monthly revenue by year and month
    def month_sort_key(item):
        try:
            month_idx = month_order.index(item['month'])
        except ValueError:
            month_idx = 99
        return (item['year'], month_idx)

    metrics['monthly_revenue'].sort(key=month_sort_key)

    # Find current month sales
    now = datetime.now()
    current_month_name = now.strftime('%B')
    current_year = now.year
    for m in metrics['monthly_revenue']:
        if m['year'] == current_year and m['month'] == current_month_name:
            metrics['current_month_sales'] = m['sales']

    # Client health from client analysis
    for client in sales_data['client_analysis']:
        status = client['status']
        if status == 'GOOD':
            metrics['client_health']['GOOD'] += 1
            metrics['client_health_list']['GOOD'].append(client['name'])
        elif status == 'WATCH':
            metrics['client_health']['WATCH'] += 1
            metrics['client_health_list']['WATCH'].append(client['name'])
        else:
            metrics['client_health']['RISK'] += 1
            metrics['client_health_list']['RISK'].append(client['name'])

        # Track outstanding by client
        if client['outstanding'] > 0:
            metrics['outstanding_by_client'][client['name']] = client['outstanding']

    # Sort outstanding by amount descending
    metrics['outstanding_sorted'] = sorted(
        metrics['outstanding_by_client'].items(),
        key=lambda x: x[1],
        reverse=True
    )

    # Expenses
    if expenses_data['summary']:
        metrics['expenses_total'] = expenses_data['summary'].get('total_expenses', 0)
    metrics['expenses_by_category'] = dict(expenses_data['by_category'])

    # Sort expenses by amount
    metrics['expenses_sorted'] = sorted(
        metrics['expenses_by_category'].items(),
        key=lambda x: x[1],
        reverse=True
    )

    # Calculate approximate gross profit
    metrics['gross_profit'] = metrics['all_time_collected'] - metrics['expenses_total']

    return metrics


def generate_obsidian_md(metrics, sales_data, expenses_data):
    """Generate the Obsidian markdown dashboard."""
    now = datetime.now()
    date_str = now.strftime('%d %B %Y')

    lines = []
    lines.append("# BoochBooch Finance Dashboard")
    lines.append("")
    lines.append(f"> **Last updated:** {date_str}  ")
    lines.append("> **Source of truth:** `sales spreadsheet.xlsx` + `BoochBooch_Expenses_Master.xlsx`  ")
    lines.append("> **Sister files:** [[BOOCHBOOCH_MASTER]] | [[May 2026 Savings Analysis]] | [[5-Month Trend Analysis]]")
    lines.append("")
    lines.append("---")
    lines.append("")

    # At a Glance
    lines.append("## 📊 At a Glance")
    lines.append("")
    lines.append("| Metric | Value |")
    lines.append("|--------|-------|")
    lines.append(f"| All-Time Revenue | **RM {metrics['all_time_revenue']:,.0f}** |")
    lines.append(f"| All-Time Collected | **RM {metrics['all_time_collected']:,.0f}** |")
    lines.append(f"| Outstanding | **RM {metrics['all_time_outstanding']:,.0f}** |")
    lines.append(f"| Collection Rate | **{metrics['collection_rate']*100:.1f}%** |")
    lines.append(f"| All-Time Expenses (tracked) | **RM {metrics['expenses_total']:,.0f}** |")
    lines.append(f"| Approx. Gross Profit | **~RM {metrics['gross_profit']:,.0f}** |")
    lines.append(f"| Active Clients | {len(metrics['unique_clients'])} |")
    lines.append(f"| Total Invoices | {metrics['total_invoices']} |")
    lines.append("")
    lines.append("> ⚠️ Expenses are undercounted — only RM {:,.0f} tracked. Real expenses higher. Receipt-to-expense automation active via Hermes.".format(metrics['expenses_total']))
    lines.append("")
    lines.append("---")
    lines.append("")

    # Monthly Revenue
    lines.append("## 📈 Monthly Revenue")
    lines.append("")
    lines.append("| Month | Sales | Collected | Pending | Rate |")
    lines.append("|-------|-------|-----------|---------|------|")

    yearly_totals = defaultdict(lambda: {'sales': 0, 'collected': 0, 'pending': 0})
    current_year = None

    for m in metrics['monthly_revenue']:
        year = m['year']

        # Print year total when year changes
        if current_year is not None and year != current_year:
            yt = yearly_totals[current_year]
            rate = (yt['collected'] / yt['sales'] * 100) if yt['sales'] > 0 else 0
            lines.append(f"| **{current_year} Total** | **RM {yt['sales']:,.0f}** | **RM {yt['collected']:,.0f}** | **RM {yt['pending']:,.0f}** | **{rate:.0f}%** |")

        current_year = year
        rate_pct = m['collection_pct'] * 100 if m['collection_pct'] <= 1 else m['collection_pct']
        lines.append(f"| {m['month']} {year} | RM {m['sales']:,.0f} | RM {m['collected']:,.0f} | RM {m['pending']:,.0f} | {rate_pct:.0f}% |")

        yearly_totals[year]['sales'] += m['sales']
        yearly_totals[year]['collected'] += m['collected']
        yearly_totals[year]['pending'] += m['pending']

    # Print final year total
    if current_year is not None:
        yt = yearly_totals[current_year]
        rate = (yt['collected'] / yt['sales'] * 100) if yt['sales'] > 0 else 0
        lines.append(f"| **{current_year} YTD** | **RM {yt['sales']:,.0f}** | **RM {yt['collected']:,.0f}** | **RM {yt['pending']:,.0f}** | **{rate:.0f}%** |")

    # ASCII bar chart
    lines.append("")
    lines.append("```")
    lines.append("Monthly trend:")
    max_sales = max((m['sales'] for m in metrics['monthly_revenue']), default=1)
    for m in metrics['monthly_revenue']:
        bar_len = int((m['sales'] / max_sales) * 8)
        bar = '█' * bar_len + '░' * (8 - bar_len)
        peak = " ← PEAK" if m['sales'] == max_sales else ""
        lines.append(f"{m['month_abbrev']}  {bar} {m['sales']:,.0f}{peak}")
    lines.append("```")
    lines.append("")
    lines.append("---")
    lines.append("")

    # Outstanding Payments
    total_outstanding = sum(amt for _, amt in metrics['outstanding_sorted'])
    lines.append(f"## 🚨 Outstanding Payments (RM {total_outstanding:,.0f})")
    lines.append("")
    lines.append("| Client | Outstanding | Status |")
    lines.append("|--------|------------|--------|")
    for client, amount in metrics['outstanding_sorted']:
        if amount > 0:
            lines.append(f"| {client} | RM {amount:,.0f} | WATCH |")
    lines.append("")
    lines.append("---")
    lines.append("")

    # Client Health
    lines.append("## 👥 Client Health")
    lines.append("")
    lines.append("| Status | Count | Clients |")
    lines.append("|--------|-------|---------|")
    good_sample = ", ".join(metrics['client_health_list']['GOOD'][:5]) + (", ..." if len(metrics['client_health_list']['GOOD']) > 5 else "")
    watch_sample = ", ".join(metrics['client_health_list']['WATCH'][:5]) + (", ..." if len(metrics['client_health_list']['WATCH']) > 5 else "")
    risk_sample = ", ".join(metrics['client_health_list']['RISK'][:3]) if metrics['client_health_list']['RISK'] else "None"
    lines.append(f"| 🟢 GOOD | {metrics['client_health']['GOOD']} | {good_sample} |")
    lines.append(f"| 🟡 WATCH | {metrics['client_health']['WATCH']} | {watch_sample} |")
    lines.append(f"| 🔴 AT RISK | {metrics['client_health']['RISK']} | {risk_sample} |")
    lines.append("")
    lines.append("---")
    lines.append("")

    # Expenses
    lines.append("## 💰 Expenses (from Hermes master)")
    lines.append("")
    lines.append("| Category | Amount | % |")
    lines.append("|----------|--------|---|")
    total_expenses = metrics['expenses_total'] if metrics['expenses_total'] > 0 else 1
    for cat, amount in metrics['expenses_sorted']:
        pct = (amount / total_expenses) * 100
        lines.append(f"| {cat} | RM {amount:,.2f} | {pct:.1f}% |")
    lines.append(f"| **Total** | **RM {metrics['expenses_total']:,.2f}** | |")
    lines.append("")
    lines.append("> Expenses tracked via `BoochBooch_Expenses_Master.xlsx`. Receipt photo → Hermes auto-logs.")
    lines.append("")
    lines.append("---")
    lines.append("")

    # Progress to Target
    current_avg = sum(m['sales'] for m in metrics['monthly_revenue'][-5:]) / min(5, len(metrics['monthly_revenue'])) if metrics['monthly_revenue'] else 0
    target = 10000
    progress_pct = (current_avg / target) * 100
    lines.append("## 🎯 Progress to RM 10K/Month")
    lines.append("")
    lines.append("| Metric | Current | Target | Progress |")
    lines.append("|--------|---------|--------|----------|")
    lines.append(f"| Monthly Revenue | ~RM {current_avg:,.0f} | RM 10,000 | {progress_pct:.0f}% |")
    lines.append(f"| Collection Rate | {metrics['collection_rate']*100:.1f}% | 95%+ | {min(100, metrics['collection_rate']*100/95*100):.0f}% |")
    lines.append(f"| Active Stockists | ~{metrics['client_health']['WATCH'] + 5} regular | 15-20 | {((metrics['client_health']['WATCH'] + 5) / 17.5) * 100:.0f}% |")
    lines.append("")
    lines.append("---")
    lines.append("")

    # Action Items
    tedboy_outstanding = sum(amt for client, amt in metrics['outstanding_sorted'] if 'tedboy' in client.lower())
    lines.append("## 📋 Action Items (this week)")
    lines.append("")
    lines.append(f"- [ ] Follow up on RM {total_outstanding:,.0f} outstanding — start with Tedboy (RM {tedboy_outstanding:,.0f} across branches)")
    lines.append("- [ ] Ninja Van Cold — waiting for their reply")
    lines.append("- [ ] Log any unreceipted expenses via Hermes (send photo → auto-log)")
    lines.append("- [ ] Fill in [[Recipes/Master Recipe]] details")
    lines.append("- [ ] Cross-reference CIMB outlet names with real business names")
    lines.append("")

    return "\n".join(lines)


def generate_html(metrics, sales_data, expenses_data):
    """Generate the light-themed HTML dashboard."""
    now = datetime.now()
    date_str = now.strftime('%d %B')
    month_name = now.strftime('%B %Y')

    # Calculate bar widths for chart (2026 data)
    monthly_2026 = [m for m in metrics['monthly_revenue'] if m['year'] == 2026]
    max_sales_2026 = max((m['sales'] for m in monthly_2026), default=1)

    # Build outstanding rows
    outstanding_rows = ""
    for client, amount in metrics['outstanding_sorted'][:10]:  # Top 10
        if amount > 0:
            # Shorten client name for display
            display_name = client.replace('@ ', '').replace('Market ', 'Mkt ')
            if len(display_name) > 22:
                display_name = display_name[:20] + "..."
            outstanding_rows += f'  <div class="table-row"><span class="name">{display_name}</span><span class="num">RM {amount:,.0f}</span></div>\n'

    # Build expense rows
    expense_rows = ""
    for cat, amount in metrics['expenses_sorted']:
        # Shorten category names
        display_cat = cat.replace('Ingredients—', '').replace('Marketing & Content', 'Marketing')
        if 'Logistics' in cat:
            display_cat = 'Logistics · Fuel'
        elif 'Base' in cat:
            display_cat = 'Ingredients · Base'
        elif 'Flavoring' in cat:
            display_cat = 'Ingredients · Flavor'
        expense_rows += f'  <div class="table-row"><span class="name">{display_cat}</span><span class="num">RM {amount:,.0f}</span></div>\n'

    # Build monthly bar chart rows
    bar_rows = ""
    for m in monthly_2026:
        width_pct = int((m['sales'] / max_sales_2026) * 100)
        bar_rows += f'  <div class="bar-row">\n'
        bar_rows += f'    <span class="month">{m["month_abbrev"]}</span>'
        bar_rows += f'<span class="bar-wrap"><span class="bar-fill" style="width:{width_pct}%"></span></span>'
        bar_rows += f'<span class="amount">RM {m["sales"]:,.0f}</span>\n'
        bar_rows += f'  </div>\n'

    # Calculate progress percentage
    current_avg = sum(m['sales'] for m in metrics['monthly_revenue'][-5:]) / min(5, len(metrics['monthly_revenue'])) if metrics['monthly_revenue'] else 0
    progress_pct = int((current_avg / 10000) * 100)

    # Tedboy outstanding total
    tedboy_outstanding = sum(amt for client, amt in metrics['outstanding_sorted'] if 'tedboy' in client.lower())
    tedboy_count = sum(1 for client, amt in metrics['outstanding_sorted'] if 'tedboy' in client.lower() and amt > 0)

    total_outstanding = sum(amt for _, amt in metrics['outstanding_sorted'])

    html = f'''<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width,initial-scale=1,maximum-scale=1">
<title>BoochBooch · Dashboard</title>
<style>
*{{margin:0;padding:0;box-sizing:border-box}}

body{{
  background:#f8f9fa;
  color:#1a1a2e;
  font-family:-apple-system,BlinkMacSystemFont,'Segoe UI','Inter',sans-serif;
  padding:24px 20px;
  max-width:600px;
  margin:0 auto;
  -webkit-font-smoothing:antialiased;
}}

/* ── Header ── */
.header{{
  margin-bottom:28px;
}}
.header .brand{{
  font-size:13px;
  font-weight:600;
  color:#6b7280;
  text-transform:uppercase;
  letter-spacing:.8px;
  margin-bottom:4px;
}}
.header h1{{
  font-size:26px;
  font-weight:700;
  color:#111827;
  letter-spacing:-.3px;
}}
.header .meta{{
  font-size:13px;
  color:#9ca3af;
  margin-top:4px;
}}

/* ── Stat Cards ── */
.stats{{
  display:grid;
  grid-template-columns:1fr 1fr;
  gap:10px;
  margin-bottom:28px;
}}
.stat{{
  background:#fff;
  border:1px solid #e5e7eb;
  border-radius:12px;
  padding:16px;
  box-shadow:0 1px 2px rgba(0,0,0,.03);
}}
.stat .label{{
  font-size:11px;
  color:#9ca3af;
  text-transform:uppercase;
  letter-spacing:.4px;
  font-weight:500;
}}
.stat .value{{
  font-size:24px;
  font-weight:700;
  margin-top:4px;
  letter-spacing:-.3px;
}}
.stat .sub{{
  font-size:11px;
  color:#9ca3af;
  margin-top:3px;
}}
.c-emerald{{color:#059669}}
.c-amber{{color:#d97706}}
.c-blue{{color:#2563eb}}
.c-rose{{color:#e11d48}}

/* ── Section ── */
.section{{
  background:#fff;
  border:1px solid #e5e7eb;
  border-radius:12px;
  padding:18px 16px;
  margin-bottom:14px;
  box-shadow:0 1px 2px rgba(0,0,0,.03);
}}
.section h2{{
  font-size:14px;
  font-weight:600;
  color:#111827;
  letter-spacing:-.2px;
  margin-bottom:14px;
}}

/* ── Bar Chart ── */
.bar-row{{
  display:flex;align-items:center;gap:10px;margin-bottom:6px;
}}
.bar-row .month{{
  width:28px;text-align:right;font-size:11px;color:#9ca3af;font-weight:500;
}}
.bar-row .bar-wrap{{
  flex:1;height:18px;background:#f3f4f6;border-radius:4px;overflow:hidden;
}}
.bar-row .bar-fill{{
  height:100%;background:#059669;border-radius:4px;min-width:2px;
}}
.bar-row .amount{{
  font-size:12px;color:#374151;font-weight:500;white-space:nowrap;width:58px;text-align:right;
}}

/* ── Table ── */
.table-row{{
  display:flex;justify-content:space-between;align-items:center;
  padding:7px 0;border-bottom:1px solid #f3f4f6;font-size:12px;
}}
.table-row:last-child{{border-bottom:none}}
.table-row.head{{
  font-size:10px;color:#9ca3af;text-transform:uppercase;letter-spacing:.4px;font-weight:600;
  padding:4px 0 8px;
}}
.table-row .name{{flex:1;color:#374151}}
.table-row .num{{width:62px;text-align:right;font-weight:500;color:#111827}}

/* ── Tags ── */
.tag{{
  display:inline-block;padding:2px 8px;border-radius:4px;font-size:10px;font-weight:600;letter-spacing:.2px;
}}
.tag-good{{background:#ecfdf5;color:#059669}}
.tag-watch{{background:#fffbeb;color:#d97706}}
.tag-risk{{background:#fef2f2;color:#dc2626}}

/* ── Progress ── */
.progress-wrap{{margin-top:8px}}
.progress-label{{
  display:flex;justify-content:space-between;font-size:11px;color:#6b7280;margin-bottom:6px;
}}
.progress-bar{{
  height:8px;background:#f3f4f6;border-radius:4px;overflow:hidden;
}}
.progress-fill{{
  height:100%;background:#2563eb;border-radius:4px;
}}

/* ── Checklist ── */
.checklist{{list-style:none}}
.checklist li{{
  font-size:12px;color:#374151;padding:5px 0;
  padding-left:20px;position:relative;
}}
.checklist li::before{{
  content:'○';position:absolute;left:0;color:#d1d5db;font-size:13px;
}}

/* ── Footer ── */
.footer{{
  text-align:center;font-size:10px;color:#d1d5db;margin-top:20px;
}}

/* ── Divider ── */
hr{{border:none;border-top:1px solid #f3f4f6;margin:14px 0}}
</style>
</head>
<body>

<div class="header">
  <div class="brand">BoochBooch Kombucha</div>
  <h1>Finance Dashboard</h1>
  <div class="meta">{month_name} · Updated {date_str} · Source: sales spreadsheet.xlsx</div>
</div>

<div class="stats">
  <div class="stat">
    <div class="label">All-Time Revenue</div>
    <div class="value c-blue">RM {metrics['all_time_revenue']:,.0f}</div>
    <div class="sub">{metrics['total_invoices']} invoices · {len(metrics['unique_clients'])} clients</div>
  </div>
  <div class="stat">
    <div class="label">Outstanding</div>
    <div class="value c-amber">RM {metrics['all_time_outstanding']:,.0f}</div>
    <div class="sub">{metrics['collection_rate']*100:.1f}% collected</div>
  </div>
  <div class="stat">
    <div class="label">{now.strftime('%B %Y')} Sales</div>
    <div class="value c-emerald">RM {metrics['current_month_sales']:,.0f}</div>
    <div class="sub">Current month</div>
  </div>
  <div class="stat">
    <div class="label">Tracked Expenses</div>
    <div class="value c-rose">RM {metrics['expenses_total']:,.0f}</div>
    <div class="sub">⚠ undercounted</div>
  </div>
</div>

<div class="section">
  <h2>Monthly Revenue · 2026</h2>
{bar_rows}</div>

<div class="section">
  <h2>Top Outstanding · RM {total_outstanding:,.0f}</h2>
  <div class="table-row head"><span class="name">Client</span><span class="num">Amount</span></div>
{outstanding_rows}</div>

<div class="section">
  <h2>Client Health</h2>
  <div class="table-row">
    <span class="name"><span class="tag tag-good">GOOD</span> Paying on time</span>
    <span class="num">{metrics['client_health']['GOOD']}</span>
  </div>
  <div class="table-row">
    <span class="name"><span class="tag tag-watch">WATCH</span> Slow or irregular</span>
    <span class="num">{metrics['client_health']['WATCH']}</span>
  </div>
  <div class="table-row">
    <span class="name"><span class="tag tag-risk">RISK</span> Possibly inactive</span>
    <span class="num">{metrics['client_health']['RISK']}</span>
  </div>
</div>

<div class="section">
  <h2>Progress · RM 10K/month target</h2>
  <div class="progress-wrap">
    <div class="progress-label"><span>Current ~RM {current_avg:,.0f}/mo</span><span>~{progress_pct}%</span></div>
    <div class="progress-bar"><div class="progress-fill" style="width:{progress_pct}%"></div></div>
  </div>
  <div style="font-size:11px;color:#9ca3af;margin-top:8px">
    Need {10000/current_avg:.1f}× growth to hit target. Based on last 5 months average.
  </div>
</div>

<div class="section">
  <h2>Expenses Breakdown</h2>
  <div class="table-row head"><span class="name">Category</span><span class="num">Amount</span></div>
{expense_rows}</div>

<div class="section">
  <h2>This Week</h2>
  <ul class="checklist">
    <li>Chase Tedboy outstanding — {tedboy_count} branches, RM {tedboy_outstanding:,.0f}</li>
    <li>Follow up Ninja Van Cold</li>
    <li>Log unreceipted expenses · send photo to Hermes</li>
    <li>Fill in recipe details in Obsidian</li>
    <li>Cross-ref CIMB outlet names with real names</li>
  </ul>
</div>

<div class="footer">
  Single source of truth: sales spreadsheet.xlsx · Built by Hermes
</div>

</body>
</html>
'''
    return html


def generate_json_data(metrics, sales_data, expenses_data):
    """Generate JSON data file for the interactive dashboard."""
    now = datetime.now()

    # Process invoices for JSON (convert dates to strings)
    invoices_json = []
    for inv in sales_data['invoices']:
        invoice_data = {
            'invoice_num': inv['invoice_num'],
            'date': inv['date'].strftime('%Y-%m-%d') if inv['date'] else None,
            'date_display': inv['date'].strftime('%d %b %Y') if inv['date'] else '',
            'month': inv['date'].strftime('%B') if inv['date'] else '',
            'year': inv['date'].year if inv['date'] else None,
            'client': inv['client'],
            'product': inv['product'],
            'qty': inv['qty'],
            'unit_price': inv['unit_price'],
            'total': inv['total'],
            'payment_terms': inv['payment_terms'],
            'due_date': inv['due_date'].strftime('%Y-%m-%d') if inv['due_date'] else None,
            'payment_status': inv['payment_status'],
            'payment_date': inv['payment_date'].strftime('%Y-%m-%d') if inv['payment_date'] else None,
            'amount_paid': inv['amount_paid'],
            'balance': inv['balance'],
        }
        invoices_json.append(invoice_data)

    # Process monthly summary
    monthly_json = []
    for m in metrics['monthly_revenue']:
        monthly_json.append({
            'year': m['year'],
            'month': m['month'],
            'month_abbrev': m['month_abbrev'],
            'total_sales': m['sales'],
            'collected': m['collected'],
            'pending': m['pending'],
            'collection_rate': m['collection_pct'],
        })

    # Process client analysis with health status
    clients_json = []
    for client in sales_data['client_analysis']:
        clients_json.append({
            'name': client['name'],
            'ytd_sales': client['ytd_sales'],
            'ytd_collected': client['ytd_collected'],
            'outstanding': client['outstanding'],
            'avg_payment_days': client['avg_payment_days'],
            'credit_limit': client['credit_limit'],
            'status': client['status'],
        })

    # Process expenses by category
    expenses_by_cat = []
    for cat, amount in metrics['expenses_sorted']:
        pct = (amount / metrics['expenses_total'] * 100) if metrics['expenses_total'] > 0 else 0
        expenses_by_cat.append({
            'category': cat,
            'amount': amount,
            'percentage': round(pct, 1),
        })

    # Build the full JSON structure
    data = {
        'generated_at': now.strftime('%Y-%m-%d %H:%M:%S'),
        'summary': {
            'all_time_revenue': metrics['all_time_revenue'],
            'all_time_collected': metrics['all_time_collected'],
            'all_time_outstanding': metrics['all_time_outstanding'],
            'collection_rate': metrics['collection_rate'],
            'total_invoices': metrics['total_invoices'],
            'unique_clients': len(metrics['unique_clients']),
            'current_month': now.strftime('%B'),
            'current_year': now.year,
            'current_month_sales': metrics['current_month_sales'],
            'expenses_total': metrics['expenses_total'],
            'gross_profit': metrics['gross_profit'],
        },
        'client_health': {
            'good': metrics['client_health']['GOOD'],
            'watch': metrics['client_health']['WATCH'],
            'risk': metrics['client_health']['RISK'],
        },
        'invoices': invoices_json,
        'monthly_summary': monthly_json,
        'clients': clients_json,
        'expenses_by_category': expenses_by_cat,
        'outstanding_by_client': [
            {'client': client, 'amount': amount}
            for client, amount in metrics['outstanding_sorted']
            if amount > 0
        ],
    }

    return json.dumps(data, indent=2, ensure_ascii=False)


def main():
    print("=" * 60)
    print("BoochBooch Finance Dashboard Generator")
    print("=" * 60)
    print()

    # Read data
    print("Reading sales spreadsheet...")
    sales_data = read_sales_data()
    if sales_data['errors']:
        for err in sales_data['errors']:
            print(f"  ⚠️  {err}")
    print(f"  ✓ {len(sales_data['invoices'])} invoices loaded")
    print(f"  ✓ {len(sales_data['monthly_summary'])} months of data")
    print(f"  ✓ {len(sales_data['client_analysis'])} clients analyzed")

    print("\nReading expenses master...")
    expenses_data = read_expenses_data()
    if expenses_data['errors']:
        for err in expenses_data['errors']:
            print(f"  ⚠️  {err}")
    print(f"  ✓ {len(expenses_data['expenses'])} expense entries")
    print(f"  ✓ {len(expenses_data['by_category'])} categories")

    # Compute metrics
    print("\nComputing metrics...")
    metrics = compute_metrics(sales_data, expenses_data)
    print(f"  ✓ All-time revenue: RM {metrics['all_time_revenue']:,.2f}")
    print(f"  ✓ Outstanding: RM {metrics['all_time_outstanding']:,.2f}")
    print(f"  ✓ Collection rate: {metrics['collection_rate']*100:.1f}%")

    # Generate outputs
    print("\nGenerating Obsidian dashboard...")
    md_content = generate_obsidian_md(metrics, sales_data, expenses_data)
    OBSIDIAN_DASHBOARD.parent.mkdir(parents=True, exist_ok=True)
    OBSIDIAN_DASHBOARD.write_text(md_content, encoding='utf-8')
    print(f"  ✓ Written to {OBSIDIAN_DASHBOARD}")

    print("\nGenerating HTML dashboard...")
    html_content = generate_html(metrics, sales_data, expenses_data)
    HTML_DASHBOARD.parent.mkdir(parents=True, exist_ok=True)
    HTML_DASHBOARD.write_text(html_content, encoding='utf-8')
    print(f"  ✓ Written to {HTML_DASHBOARD}")

    print("\nGenerating JSON data for interactive dashboard...")
    json_content = generate_json_data(metrics, sales_data, expenses_data)
    JSON_DATA.parent.mkdir(parents=True, exist_ok=True)
    JSON_DATA.write_text(json_content, encoding='utf-8')
    print(f"  ✓ Written to {JSON_DATA}")

    print("\n" + "=" * 60)
    print("Dashboard generation complete!")
    print("=" * 60)

    # Summary
    print(f"\nKey Metrics:")
    print(f"  • Revenue: RM {metrics['all_time_revenue']:,.0f}")
    print(f"  • Collected: RM {metrics['all_time_collected']:,.0f}")
    print(f"  • Outstanding: RM {metrics['all_time_outstanding']:,.0f}")
    print(f"  • Expenses: RM {metrics['expenses_total']:,.0f}")
    print(f"  • Clients: {len(metrics['unique_clients'])} unique")
    print(f"  • Invoices: {metrics['total_invoices']}")


if __name__ == "__main__":
    main()
