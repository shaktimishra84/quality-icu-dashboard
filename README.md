# ICU-Wise Quality Dashboard

This app builds an ICU-wise dashboard from:

- bundled file: `data/QUALITY DATA (30.10.25) modified.xlsx`
- or any uploaded `.xlsx` in the app sidebar

## What it shows

- ICU-level filters and month-range filters
- Two views in sidebar `Navigate`:
  - `Overall Dashboard`
  - `Individual ICU Monthly` (single ICU monthly breakdown page)
- KPI cards (patients, admissions, deaths, death rate, SMR, procedure complication rate)
- Culture positivity rates (blood, urine, tracheal, other)
- Monthly trend chart by ICU
- Death rate chart by ICU
- Indicator heatmap (VAP/HAP/CLABSI/CAUTI/re-adm/re-intu/self-ext/other error)
- Procedure complication rate by ICU
- Download of filtered data as CSV

## Run

```bash
cd "/Users/shakti/Downloads/Quality Dash Board"
python3 -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
streamlit run app.py
```

## Publish Online (Streamlit Community Cloud)

1. Push this folder to a GitHub repo.
2. Open [https://share.streamlit.io/](https://share.streamlit.io/).
3. Click **New app** and select your repo.
4. Set:
   - Main file path: `app.py`
   - Branch: your default branch
5. Deploy.

The deployed app will load `data/QUALITY DATA (30.10.25) modified.xlsx` automatically, and you can still upload another file from the sidebar.

## Notes on your file format

- The workbook has repeated ICU header blocks; the app removes repeated headers automatically.
- ICU names are forward-filled when blank within each ICU block.
- Excel serial dates in `MONTH` are converted to month values.
