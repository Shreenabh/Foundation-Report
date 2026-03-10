# 🎓 Foundation-to-Elite Academic Dashboard

Customised for DASHBOARD_DATA_MF_FINAL.xlsx (32 JEE students, 5 centres, 76+ tests).

## Quick Start

```bash
pip install -r requirements.txt
streamlit run app.py
```

Then upload `DASHBOARD_DATA_MF_FINAL.xlsx` in the sidebar.

## 10 Dashboard Pages

| # | Page | Description |
|---|------|-------------|
| 1 | 🏠 Overview | Metrics, tier distribution, score histograms |
| 2 | 🏫 Centre-wise | Box plots, tier breakdown by centre (AB, CB, EB, HO, SB) |
| 3 | 📚 Course-wise | Batch-wise comparison (since all students are JEE) |
| 4 | 📊 Tier Analysis | Tier frequency, heatmaps, scores by tier |
| 5 | 📈 Test Trends | NCERT/Foundation/Class 11/Class 12 trends |
| 6 | 📖 Subject Breakdown | Category averages (no subject-level data in this file) |
| 7 | 🔬 Student Deep Dive | Individual profiles, full test trajectory, percentile rank |
| 8 | 🔮 Predictor Engine | ML model, batch tier prediction table, all students ranked |
| 9 | 🎯 What-If Simulator | Interactive sliders, tier predictions, centre-wise forecasts |
| 10 | 📄 Summary Report | Download printable Word document |

## Detected Columns from Your Data

- **NCERT Tests (10):** CT1_NCERT through TS3_NCERT
- **Foundation Tests (5):** CAT1_Foundation through CAT4_Foundation
- **Class 11 Tests (19):** CLASS 11 CAT-1 through CLASS 11 CAT-11
- **Class 12 Tests (42):** CLASS 12 PRT-2 through CLASS 12 FTSM-28
- **Final Exam:** JEE MAIN -26 (percentile)
- **Tier Assignment:** Based on JEE Main percentile tiers

## Tier Definitions (JEE Main Percentile)

| Tier | Range |
|------|-------|
| 🟣 Exceptional | ≥ 99.9 |
| 🔵 Elite | 99.5 – 99.9 |
| 🟢 Strong | 98 – 99.5 |
| 🟡 Competitive | 90 – 98 |
| 🟠 Needs Focus | < 90 |
