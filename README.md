# Survey Dashboard

Interactive dashboard for exploring survey results with demographic filters.

## Setup

```bash
pip install -r requirements.txt
```

## Run

```bash
streamlit run app.py
```

Then open the URL shown in your terminal (usually `http://localhost:8501`).

## Features

- **Sidebar filters**: slice all charts by Country, Age group, Gender, Household income, and Urbanicity
- **Demographic questions**: see breakdowns for all screener/demo variables
- **Survey questions**: every question shown with the appropriate chart type:
  - Single-choice → horizontal bar chart (% of respondents)
  - Battery/scale questions → stacked bar chart per statement
  - Multi-select questions → bar chart showing % who selected each option
- **Expandable questions**: click any question to expand its chart; click again to collapse
- **Live n=**: the sidebar always shows how many respondents match your current filters

## Files

| File | Description |
|------|-------------|
| `app.py` | Streamlit dashboard application |
| `requirements.txt` | Python dependencies |
| `Sample data file.xlsx` | Survey data (raw data + datamap) |
