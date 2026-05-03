# 📈 Investment Tracker

A local web app for tracking options (cash-secured puts), ETFs, and stocks — with live price data via yfinance and an AI assistant powered by Claude.

![Python](https://img.shields.io/badge/Python-3.9%2B-blue) ![Flask](https://img.shields.io/badge/Flask-3.0%2B-lightgrey) ![License](https://img.shields.io/badge/license-MIT-green)

---

## Features

- **Options tab** — log cash-secured puts, track open/closed/expired/assigned trades, P&L per trade
- **ETFs & Stocks tabs** — track long positions with entry/exit prices and running P&L
- **Dashboard** — monthly income summary, capital deployed, goal progress bars, P&L charts
- **Live prices** — fetches current quotes via yfinance on demand
- **Watchlist** — curated tickers for new trade ideas
- **AI assistant** — Claude-powered chat for portfolio questions, trade alerts, and suggestions
- **Data persists in Excel** — all trades stored in `investment_data.xlsx`; no database needed

---

## Setup

### 1. Clone the repo

```bash
git clone https://github.com/YOUR_USERNAME/investment-tracker.git
cd investment-tracker
```

### 2. Set your Anthropic API key (required for AI features)

The AI assistant uses Claude. Get a free API key at [console.anthropic.com](https://console.anthropic.com).

**Mac/Linux:**
```bash
export ANTHROPIC_API_KEY=your_key_here
```

**Windows:**
```cmd
set ANTHROPIC_API_KEY=your_key_here
```

> **Tip:** Add this to your `.bashrc` / `.zshrc` / PowerShell profile so you don't have to set it every session. The AI features are optional — the tracker works without a key, but the chat and alerts won't function.

### 3. Start the app

**Mac/Linux:**
```bash
bash start.sh
```

**Windows:**
```cmd
start.bat
```

Then open **http://localhost:5050** in your browser.

---

## Excel File Structure

All data lives in `investment_data.xlsx`. A sample file with fake demo trades is included so you can see the expected format right away. **Clear the sample data and replace with your own trades before real use.**

| Sheet | Purpose |
|-------|---------|
| `Options` | Cash-secured puts (and other option strategies) |
| `ETFs` | ETF long positions |
| `Stocks` | Individual stock positions |
| `Settings` | Total capital, monthly income goal (min/max) |
| `Watchlist` | Tickers to monitor for new trades |

> **Important:** `investment_data.xlsx` is in `.gitignore` — your real trade data will never be accidentally committed.

---

## Requirements

- Python 3.9+
- See `requirements.txt` for packages (Flask, openpyxl, pandas, yfinance, anthropic)

---

## Notes

- The app runs entirely locally — no data leaves your machine except for yfinance price lookups and Claude API calls
- Tested on macOS and Windows; should work on Linux
- Port is hardcoded to `5050` in `server.py` — change `app.run(port=5050)` if needed
