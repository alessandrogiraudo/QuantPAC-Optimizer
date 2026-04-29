# QuantPAC 📈
*A Quantitative Framework for Capital Accumulation Plans*

![Python Version](https://img.shields.io/badge/python-3.10%2B-blue)
![Dependencies](https://img.shields.io/badge/dependencies-yfinance%20%7C%20scipy%20%7C%20openpyxl-lightgrey)
![License](https://img.shields.io/badge/license-MIT-green)

QuantPAC is a Python framework for the optimization of capital accumulation plans. It integrates Markowitz, Risk Parity, and Black-Litterman models with Momentum and Trend Following analysis. The system automates data downloads from Yahoo Finance, calculates risk metrics, and translates optimal weights into monetary amounts for real-world execution.

---

## 🏗️ System Architecture

The project is built around two independent but interconnected Jupyter notebooks sharing a single data source. The single-file design ensures that adding a new instrument automatically propagates to both notebooks without code changes.

| Component | File | Core Function |
| :--- | :--- | :--- |
| **Data & Config** | `Idea_template.xlsx` | Purchase history, instrument list, budget parameters |
| **Optimizer** | `QuantPAC_Optimizer.ipynb` | Portfolio optimization and weekly order recommendation |
| **RiskManager** | `PAC_RiskManager.ipynb` | Advanced risk analytics (VaR, Drawdown, Stress Testing) |

> [!WARNING]
> **Operational Note**
> The Excel file must be *closed* (in Excel or LibreOffice) before running the output cells. An open file maintains an exclusive lock on the filesystem, causing `openpyxl` to raise a `PermissionError`.

---

## 🧠 Notebook 1: The Optimizer

The Optimizer calculates the optimal capital allocation for the next trading session based on five distinct quantitative models:

1. **Maximum Sharpe Ratio** (Markowitz, 1952)
2. **Minimum Volatility**
3. **Risk Parity** (Equal Risk Contribution)
4. **Momentum & Trend Following**
5. **Black-Litterman Model** (1990)

### The Black-Litterman Edge
To overcome the extreme sensitivity of the Markowitz model to expected return estimates ($\hat{\boldsymbol{\mu}}$), the framework implements Bayesian updating. It combines market equilibrium priors with subjective investor views:

$$\hat{\boldsymbol{\mu}}_{\mathrm{BL}} = \mathbf{M}^{-1}\!\Bigl[(\tau\hat{\boldsymbol{\Sigma}})^{-1}\boldsymbol{\Pi} + \mathbf{P}^\top\boldsymbol{\Omega}^{-1}\mathbf{q}\Bigr]$$

### Integer Allocation & Dip-Buying
The optimal continuous weights are translated into exact monetary amounts (EUR) using the **Largest Remainder Method** to respect broker constraints. An automated contrarian rule (*Value Averaging*) automatically increases the investment amount if an asset experiences a significant drawdown.

---

## 🛡️ Notebook 2: The Risk Manager

While the Optimizer answers *"where to invest"*, the Risk Manager answers *"how much can I lose, and under what circumstances?"*

- **Value at Risk (VaR):** Historical and Parametric calculation.
- **Conditional VaR (CVaR):** Expected shortfall for coherent risk measurement.
- **Volatility Targeting:** Dynamic scaling factor to keep portfolio volatility near a target $\sigma^*$.
- **Historical Stress Testing:** Simulating market crashes on the current portfolio configuration.

> *"CVaR answers the question that VaR ignores: when things go really wrong, exactly how bad can they get?"*

### Risk Contribution Breakdown
By applying Euler's theorem to homogeneous functions, the framework decomposes the exact risk contribution of each asset:

$$\text{RC}_i = w_i \cdot \frac{\partial \sigma_p}{\partial w_i} = \frac{w_i\,(\hat{\boldsymbol{\Sigma}}\mathbf{w})_i}{\sigma_p}$$

---

## ⚠️ Methodological Limits & Disclaimers

- **Non-Normality of Crypto Assets:** BTC and ETH exhibit extreme excess kurtosis (> 5–10) and negative skewness. Parametric VaR significantly underestimates real risk for these assets.
- **Stationarity Assumption:** Financial markets exhibit regime-switching and structural breaks. A 2-year lookback is used as a compromise for local stationarity.
- **Estimation Error:** Historical expected returns $\hat{\boldsymbol{\mu}}$ are a noisy signal for future returns. Models ignoring $\hat{\boldsymbol{\mu}}$ (like Minimum Volatility and Risk Parity) often perform better out-of-sample.
