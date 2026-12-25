# ShopEasy Sales Analysis

A Streamlit app that takes raw online-shop orders from cleaning to dashboard.

**[Open the live app](https://shopeasy-sales-analysis.streamlit.app/)** · **[Landing page](https://YOUR-USERNAME.github.io/shopeasy-sales-analysis/)**

## Features
- Data cleaning: duplicates, spellings, dates and missing values
- KPIs: revenue, orders, average order value and profit margin
- Interactive charts and a city selector
- Project item classification and CAR (Context, Action, Result) table
- Data source ethics register, segment analysis and citation
- Excel report export with formulas

## Run locally
```bash
pip install -r requirements.txt
python -m streamlit run app.py
```

## Structure
```
├── app.py              Streamlit app
├── requirements.txt    Python packages
├── Data/               Input CSV files
└── docs/index.html     Landing page (GitHub Pages)
```

## Data
All data is synthetic practice data. It does not describe any real company.

## Tools
Python, pandas, Streamlit, Altair, Matplotlib, openpyxl
