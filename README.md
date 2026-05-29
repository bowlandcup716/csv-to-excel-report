cd ~/portfolio && cat > README.md << 'EOF'
# CSV to Excel Report Generator

Python script that reads any CSV file and auto-generates a formatted Excel report with:
- Bar chart (monthly revenue)
- Line chart (clients per month)
- KPI Summary sheet (total revenue, avg monthly, best month, hourly rate)
- Color-coded headers and alternating row styles

## Usage
```bash
pip install pandas matplotlib openpyxl
python3 csv_to_report.py
```

## Output
- `freelance_report.xlsx` — 3-sheet Excel report with embedded charts
- `sample_data.csv` — sample input data

## Tech
Python · Pandas · Matplotlib · OpenPyXL
EOF
git add README.md && git commit -m "Add README" && git push