# Predicting Flight Arrival Delays (BTS On-Time Performance, 2025)

Clejah Daniel-
CPSC 4300 final project. 
Goal is to predict, before departure, whether a scheduled domestic US flight arrives 15+ minutes late (`ARR_DEL15`).

Models: a PyTorch logistic regression (baseline) and a PyTorch neural network with embeddings (alternative),
compared with rolling-origin (train on earlier months, test on a later month) evaluation.

## Setup
Python 3.10+ (developed and tested on Python 3.13.12 with PyTorch 2.13.0, scikit-learn 1.9.0 and pandas 3.0.3).

```
pip install -r requirements.txt
```

## Data
Raw data is not committed (large). Download it from the Bureau of Transportation Statistics:

1. Go to https://www.transtats.bts.gov/Fields.asp?gnoyr_VQ=FGJ ("On-Time: Reporting Carrier On-Time Performance (1987-present)") and click **Download**.
2. Set Filter Year = 2025 and Filter Period = one month. Check only these 15 fields:
   `YEAR, MONTH, DAY_OF_MONTH, DAY_OF_WEEK, FL_DATE, OP_UNIQUE_CARRIER, ORIGIN, DEST, CRS_DEP_TIME, CRS_ARR_TIME, ARR_DEL15, CANCELLED, DIVERTED, CRS_ELAPSED_TIME, DISTANCE`
   (uncheck the extra airport/market ID boxes that Origin and Dest turn on).
3. Download, unzip, and save the CSV as `data/T_ONTIME_2025_MM.csv` (e.g. `T_ONTIME_2025_01.csv`).
4. Repeat for each month. The notebook uses every month it finds in `data/` (at least 3 are needed).

## Run
```
jupyter notebook final_project.ipynb     # or: jupyter nbconvert --to notebook --execute --inplace final_project.ipynb
```
Run all cells top to bottom. Paths are relative to this folder. Seeds are fixed (`SEED = 42`, `SEEDS = [0, 1, 2]`).
Outputs: `figures/*.png` (report figures) and `results/*.csv` (tables).

## Files
- `final_project.ipynb`: full analysis (data, EDA, models, tuning, evaluation, cases of interest)
- `build_report.py`: builds a report `.docx` from `results/` and `figures/` (run the notebook first; needs `python-docx`), e.g. `python build_report.py Final_Report_v2.docx`
- `Final_Report_v2.docx`, `Final_Report_v2.pdf`: the final report (IEEE style, all 14 carriers in the group table); `Final_Report_v2_plain.txt` is the same text in plain form for pasting into a template
- `Final_Report.docx`, `Final_Report.pdf`, `Final_Report_plain.txt`: the earlier draft (group table shows the 8 largest carriers)
- `data/`: raw monthly CSVs (not committed)
- `figures/`, `results/`: generated outputs
- `archive/`: Checkpoint 1 and 2 notebooks, their figures and the original BTS downloads, kept for reference (see `archive/README.md`)

## Leakage controls
`ARR_DEL15`, `CANCELLED`, `DIVERTED` and the date are never predictors. Splits are by month, in time order, with assertions in the notebook.
Encoders and scalers are fit on training data only. Hyperparameters are tuned on the earliest split, before any test month.

## Contributions
Solo project: all work by the author. AI use: Claude Code helped write code and drafts; the author reviewed and checked results.
