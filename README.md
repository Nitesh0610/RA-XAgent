# RA-XAgent: Explainable and Risk-Aware Agentic AI for Financial Decision Support

Code for the paper *"Explainable and Risk-Aware Agentic AI for Financial Decision Support: Evidence from NIFTY 50 and S&P 500"*
by Nitesh Kaushik, Parveen Singla (Amity School of Engineering and Technology, Amity University Haryana) and
Pankaj Kr. Varshney (Department of Computer Science, IITM, GGSIPU, New Delhi). Corresponding author: niteshkaushik007@gmail.com.

RA-XAgent is a five-agent decision-support framework (perception, forecasting, risk, explanation, governor) evaluated on
NIFTY 50 and S&P 500 daily data with a nested walk-forward design (validation 2011-2014, test 2015-2025, fresh hold-out 2026).

## Reproduce
```
pip install -r requirements.txt
python agentic_fin.py      # downloads index and VIX data from Yahoo Finance into data/, runs all experiments (~2-5 min)
python build_paper.py      # rebuilds the manuscript tables from results/results.json
```
Windows users can simply double-click `RUN_ME.bat`.

## Contents
- `agentic_fin.py` - data download, features, agents, walk-forward evaluation, statistics and figures
- `build_paper.py` - fills every number in the manuscript from `results/results.json` and checks worded claims against the results
- `results/` - results reported in the paper (`results.json`, daily decisions `N_daily.csv` / `S_daily.csv`, figure data)
- `figures/` - figures used in the paper

Data: Yahoo Finance (^NSEI, ^INDIAVIX, ^GSPC, ^VIX), 1 Jan 2008 - 28 Nov 2026. Random seed 42.
