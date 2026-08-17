# Amrita Exam Duty Dashboard v2

This version is specifically designed for the provided Amrita School of Computing
exam-duty workbook.

## Workbook structure supported

The workbook can contain:

- Title rows
- Weekday row
- Duty header row
- Requirement row
- Faculty rows
- Final totals row

Example duty headers:

`11-08-2026 FN`
`11-08-2026 AN`
`13-08-2026 FN`

Faculty structure:

`Sl No | Title | Name | duty columns...`

Assignment values:

- `ü`, `✓`, `✔`, `x` -> Invigilation
- `Squad` -> Squad

Requirement values:

- `25`
- `25 (5 Squad)`
- `26 (3 Squad)`

## Install

```bash
rm -rf .venv
python3.12 -m venv .venv
source .venv/bin/activate
python -m pip install --upgrade pip setuptools wheel
pip install -r requirements.txt
```

## Run

```bash
streamlit run app.py
```

## Dashboard

Includes:

- Faculty workload
- Date/session filtering
- FN/AN analysis
- Invigilation/Squad filtering
- Faculty-specific schedule
- Date-specific schedule
- Required vs assigned analysis
- Shortage detection
- CSV export
- Excel export
- Workbook parser diagnostics
# Exam_duty_dashboard
