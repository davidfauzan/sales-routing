# Salesman Routing Dashboard

## Files
- `app.py`: Streamlit application.
- `.streamlit/config.toml`: light theme and brand colors.
- `data/salesman_routing.xlsx`: source workbook for Low Value and High Value routing.
- `data/rollout_boundaries.geojson`: simplified 514-feature kabupaten/kota boundary map generated from the supplied shapefile.

## Run locally
```bash
pip install -r requirements.txt
streamlit run app.py
```

## Deploy on Streamlit Community Cloud
1. Push this folder to a GitHub repository.
2. In Streamlit Community Cloud, select the repository and `app.py`.
3. Ensure `requirements.txt`, `.streamlit/config.toml`, and `data/salesman_routing.xlsx` are committed.
4. The supplied kabupaten/kota map is already included as `data/rollout_boundaries.geojson`.

## Data assumptions
- Low Value and High Value are global routing scheme choices.
- City allocations are configured independently with SE and/or SMIX headcount.
- Daily omzet and EC are calculated as the sum of (headcount × per-salesman template total).
- The call plan table shows one selected template at a time.
- Monthly projection is intentionally excluded.
