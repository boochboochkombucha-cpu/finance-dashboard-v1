# Finance Dashboard v1

Live finance dashboard for BoochBooch Kombucha — reads from Excel spreadsheets and generates interactive HTML, static HTML, and Obsidian markdown dashboards.

## Files

| File | Purpose |
|------|---------|
| `boochbooch_dashboard.py` | Python script — reads Excel, generates all outputs |
| `Dashboard_Interactive.html` | Interactive browser dashboard (sort, filter, drill-down) |
| `Dashboard.html` | Static light-themed HTML (good for screenshots) |
| `Dashboard.md` | Obsidian markdown dashboard |

## Data Sources

- **Sales spreadsheet:** `~/Desktop/BoochBooch Kombucha/Finance summary/sales spreadsheet.xlsx`
- **Expenses master:** `~/Desktop/BoochBooch Kombucha/Finance summary/BoochBooch Expenses/BoochBooch_Expenses_Master.xlsx`

Excel is the single source of truth — the script only reads, never writes.

## Usage

```bash
# Generate all dashboards + JSON data
python3 boochbooch_dashboard.py

# View interactive dashboard
cd "$(dirname "$0")" && python3 -m http.server 8765
# Then open http://localhost:8765/Dashboard_Interactive.html
```

## Features

- 166 invoices across 52 clients
- Monthly revenue bar chart (2025/2026 toggle)
- Sortable outstanding payments table
- Searchable client list with health tags
- Click-to-drill-down invoice history
- URL hash persistence (survives refresh)
- Mobile responsive
- No external dependencies (vanilla HTML/CSS/JS)

## Requirements

- Python 3
- openpyxl (`pip install openpyxl`)

## Built by

Hermes + Claude Code · May 2026
