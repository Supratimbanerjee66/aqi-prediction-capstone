# Predicting the Air Quality Index (AQI) of Five Indian Cities

**IDRA Capstone Project – Data Science and AI** · Brainware University · Supratim

Dataset: `data/P_8_city_day.csv` – 18,265 daily records for 5 cities (Bangalore, Chennai, Delhi, Kolkata, Mumbai),
2015-01-01 → 2024-12-31, 12 pollutants, `AQI`, `AQI_Bucket`.

The project follows the full workflow required by the capstone guide: problem definition → cleaning →
preprocessing → EDA → statistical analysis → feature engineering → modelling → evaluation → findings → recommendations.

## Key findings
| Item | Result |
|---|---|
| Data quality | Complete, no duplicates; **but** PM2.5 > PM10 in 42.3 % of rows, NOx < NO2 in 29.5 %, AQI_Bucket agrees with the AQI in only 16.2 % |
| Statistics | All variables ≈ uniform & mutually independent; AQI unrelated to pollutants (max \|r\| = 0.011), city, year, season, weekday; no autocorrelation |
| Regression (supplied AQI) | Best test R² ≈ 0 for all 6 models (final Ridge: R² = −0.0002, RMSE 144.6 = baseline); unpruned forest over-fits (train R² 0.86, test −0.016) |
| Classification (AQI_Bucket) | Accuracy 16.6 % vs 16.7 % chance; AUC (AQI > 300) = 0.498 |
| Permutation test | p = 0.46 – no signal in the features |
| Positive control | Same pipeline predicts a CPCB-computed reference AQI with R² = 0.9999 (Random Forest) → the null result comes from the data, not the method |

## Structure
```
data/        P_8_city_day.csv (raw), cleaned_city_day.csv
notebooks/   AQI_Prediction_Capstone.ipynb   – full workflow
src/         capstone_analysis.py (same code as a script), make_notebook.py
figures/     14 report figures (PNG)
outputs/     result tables (CSV) + results.json (every number quoted in the report)
models/      final_model.joblib
report/      Capstone_Report.pdf (submission), Capstone_Report.docx (editable), build_report.py
```

## Reproduce
```bash
pip install -r requirements.txt
python src/capstone_analysis.py      # ~10 min on one CPU; writes figures/, outputs/, models/
python report/build_report.py        # rebuilds the DOCX report from outputs/results.json
```
Random seed: 42.
