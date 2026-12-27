# QuantPAC 
*A Quantitative Framework for Capital Accumulation Plans*

![Python Version](https://img.shields.io/badge/python-3.10%2B-blue)
![Dependencies](https://img.shields.io/badge/dependencies-yfinance%20%7C%20scipy%20%7C%20openpyxl-lightgrey)
![License](https://img.shields.io/badge/license-MIT-green)

QuantPAC is a Python framework for the optimization of capital accumulation plans. It integrates Markowitz, Risk Parity models with Momentum and Trend Following analysis. The system automates data downloads from Yahoo Finance, calculates risk metrics, and translates optimal weights into monetary amounts for real-world execution.

---

## Quick Start

Requires Python 3.10+ and a **Trade Republic** CSV export with the full history.

```bash
pip install -r requirements.txt jupyter
python Scripts/converti_banca.py    # first run: creates privato/
# copy the bank CSV into privato/, then run it again and answer the questions
python Scripts/converti_banca.py
```

Then open the notebooks **inside `privato/`** and run all cells. `privato/` is ignored by Git: your data never leaves your machine through the repository. Do not run the notebooks in `Scripts/` with real data.

- Change your settings: `python Scripts/converti_banca.py --configura`
- Get an updated notebook after `git pull`: rename or delete the copy in `privato/` and run the script again.

---

## System Architecture

The project is built around two independent but interconnected Jupyter notebooks sharing a single data source. The single-file design ensures that adding a new instrument automatically propagates to both notebooks without code changes.

| Component | File | Core Function |
| :--- | :--- | :--- |
| **Data & Config** | `privato/Idea.xlsx` (layout: `data/Idea_template.xlsx`) | Purchase history, instrument list, budget parameters |
| **Converter** | `Scripts/converti_banca.py` | Bank export (CSV) to Excel |
| **Optimizer** | `QuantPAC_Optimizer.ipynb` | Portfolio optimization and weekly order recommendation |
| **RiskManager** | `PAC_RiskManager.ipynb` | Advanced risk analytics (VaR, Drawdown, Stress Testing) |

> [!WARNING]
> **Operational Note**
> The Excel file must be *closed* (in Excel or LibreOffice) before running the output cells. An open file maintains an exclusive lock on the filesystem, causing `openpyxl` to raise a `PermissionError`.

---

## Notebook 1: The Optimizer

The Optimizer calculates the optimal capital allocation for the next trading session based on five quantitative models:

1. **Equal Weight**
2. **Maximum Sharpe Ratio** (Markowitz, 1952)
3. **Minimum Volatility**
4. **Risk Parity** (Equal Risk Contribution)
5. **Momentum**

The weekly order uses **Risk Parity**, gradually shifting to Minimum Volatility over the last 5 years of a 30-year plan. Metrics use 2 years of weekly data.

### Integer Allocation & Dip-Buying
The optimal continuous weights are translated into exact monetary amounts (EUR) using the **Largest Remainder Method** to respect broker constraints. An automated contrarian rule (**Dip-Buying**) adds a fixed extra amount when an instrument's return over the last *L* calendar days falls below the threshold set in `Config` (default: -7% over 30 days), up to the per-instrument maximum.

---

## Notebook 2: The Risk Manager

While the Optimizer answers *"where to invest"*, the Risk Manager answers *"how much can I lose, and under what circumstances?"* It uses 3 years of history.

- **Value at Risk (VaR):** Historical and Parametric calculation.
- **Conditional VaR (CVaR):** Expected shortfall for coherent risk measurement.
- **Volatility Targeting:** Dynamic scaling factor to keep portfolio volatility near a target $\sigma^*$.
- **Historical Stress Testing:** Simulating market crashes on the current portfolio configuration.

> *"CVaR answers the question that VaR ignores: when things go really wrong, exactly how bad can they get?"*

### Risk Contribution Breakdown
By applying Euler's theorem to homogeneous functions, the framework decomposes the exact risk contribution of each asset:

$$\text{RC}_i = w_i \cdot \frac{\partial \sigma_p}{\partial w_i} = \frac{w_i\,(\hat{\boldsymbol{\Sigma}}\mathbf{w})_i}{\sigma_p}$$

---

## Methodological Limits & Disclaimers

- **Non-Normality of Crypto Assets:** BTC and ETH exhibit extreme excess kurtosis (> 5–10) and negative skewness. Parametric VaR significantly underestimates real risk for these assets.
- **Stationarity Assumption:** Financial markets exhibit regime-switching and structural breaks. A 2-year lookback (Optimizer; 3 years in the Risk Manager) is used as a compromise for local stationarity.
- **Estimation Error:** Historical expected returns $\hat{\boldsymbol{\mu}}$ are a noisy signal for future returns. Models ignoring $\hat{\boldsymbol{\mu}}$ (like Minimum Volatility and Risk Parity) often perform better out-of-sample.
