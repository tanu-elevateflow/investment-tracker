#\!/bin/bash
echo "Installing dependencies..."
pip install flask openpyxl pandas yfinance anthropic --quiet 2>/dev/null || pip3 install flask openpyxl pandas yfinance anthropic --quiet

echo ""
echo "Starting Investment Tracker..."
echo "Open http://localhost:5050 in your browser"
echo "Press Ctrl+C to stop"
echo ""
python server.py 2>/dev/null || python3 server.py
