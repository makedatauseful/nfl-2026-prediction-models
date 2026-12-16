# NFL 2026 Power Ratings & Game Prediction Models

An analytical sports modeling workbook built in Microsoft Excel using **Solver** to evaluate NFL team strength and predict game outcomes for the 2026 season (**207 games**).

## 📊 Workbook Structure (`games.xlsx`)

1. **`Least Squares`** — Baseline team power ratings minimizing Sum of Squared Errors (SSE) on point differential, including home-field advantage (`Home Edge ≈ +0.44`). Winner prediction accuracy: **75.36%** (`RMSE = 10.93`).
2. **`Schedule Strength`** — Strength of Schedule (SOS) calculating average opponent rating across all played matchups.
3. **`Absolute value`** — Robust ratings minimizing Mean Absolute Deviation (MAD) to reduce the impact of blowout games. Accuracy: **76.81%** (`MAD = 8.16`).
4. **`Offense Defense`** — Decomposes overall team strength into offensive and defensive ratings to predict individual team scores (`RMSE = 8.29`).
5. **`Win Loss`** — Logistic regression model maximizing log-likelihood (`Sum Ln Likelihood = -93.11`) to estimate home win probability (`Chance Win %`).
6. **`Super Bowl`** — Out-of-sample validation: trained on the first 189 games and tested blind on the final 18 games (**72.22%** test accuracy).
7. **`Team List`** — Master summary table aggregating ratings and rankings for all 32 NFL teams across every model.
8. **`Predictions`** — Interactive matchup calculator generating point spreads, projected scores, and win probabilities across all models.

## 🛠 Methods & Tools
* **Optimization:** Excel Solver (`GRG Nonlinear`, `Simplex LP`)
* **Statistical Modeling:** Ordinary Least Squares (OLS), Least Absolute Deviations (MAD), Maximum Likelihood Estimation (MLE), Out-of-Sample Validation
* **Excel Functions:** `VLOOKUP`, `AVERAGEIF`, `SUMIF`, `COUNTIF`, `RANK`, `EXP`, `LN`, `IFERROR`
