# Safety Performance Dashboard (Excel + Web)

## Files
- `Safety_Performance_Dashboard_2025-26.xlsx`: Enhanced workbook. Original sheets are retained; new Dashboard, Data Entry and Metric Guide sheets are added.
- `app.py`: Local Flask dashboard with editable monthly records and SQLite persistence.
- `seed_data.json`: Initial monthly values extracted from the uploaded workbook.
- `templates/index.html`: Interactive dashboard with 10 charts, KPI cards, month filter, add/edit form and light/dark theme.
- `requirements.txt`: Python dependencies.

## Run on Windows
Open CMD in this folder and run:
```cmd
py -m venv .venv
.venv\Scripts\activate
pip install -r requirements.txt
python app.py
```
Open http://127.0.0.1:5055

First run imports the supplied FY 2025-26 monthly data into `safety_performance.db`. Data added in the web app is stored locally in SQLite. Existing months are updated when saved with the same month label. Use Export CSV or Export Excel for backups.

Charts use Chart.js from a CDN and need internet access. The workbook's original sheets are preserved. Formula cells were loaded using the workbook's last-calculated values where available; review source metric definitions before formal reporting.
