# Insurance Claim Fraud Detection & Settlement Amount Estimation

**HCL Capstone Project — III Year Engineering (Advanced ML Practicum)**

End-to-end machine learning pipeline on `insurance_fraud_claims.csv` solving two linked insurance business problems:
1. **Binary Classification (`fraud_flag`):** Identify fraudulent claims (`1`) vs. genuine claims (`0`) to prioritize Special Investigation Unit (SIU) review.
2. **Continuous Regression (`claim_settlement_amount`):** Estimate expected settlement payouts to replace a manual spreadsheet reserving heuristic.

All 102 sequential capstone questions (Sections 0–32) are implemented, executed, and verified with **0 errors** and **22 embedded charts** in [`insurance_ML_Project_SOLUTION.ipynb`](insurance_ML_Project_SOLUTION.ipynb).

---

## Project Overview

A composite insurer underwriting **Auto, Health, Property, and Life** policies through **Direct, Agent, Broker, and Online** channels experienced upward loss-ratio drift in three regional clusters even while headline claim frequency remained flat. The raw legacy extract came from a hurried policy-administration-system cutover containing missingness, mixed currency text, inconsistent casing/whitespace, spelling typos, multi-format dates, duplicates, and physically impossible numeric entries.

This project audits and reconciles the dataset, engineers domain-specific ratio and interaction features, trains all **six required algorithm families** (plus balanced Logistic Regression and a Soft Voting Ensemble), evaluates class-imbalance handling via class weighting and threshold tuning, checks model stability and interpretability, and saves trained production artifacts.

---

## Dataset Summary & Data Quality Cleaning

| Stage / Anomaly | Verified Count / Detail |
| :--- | :--- |
| Raw dataset (`insurance_fraud_claims.csv`) | `5,566` rows × `25` columns (`4.540 MB` deep memory) |
| Exact duplicates removed | `66` rows (`1.19%`) → `5,500` unique rows (`5,500` unique `policy_id`) |
| Missing values (6 columns, pre-imputation) | `days_to_report_claim`: `428` (`7.78%`), `annual_premium`: `372` (`6.76%`), `occupation_risk_category`: `360` (`6.55%`), `credit_score`: `327` (`5.95%`), `sum_insured`: `296` (`5.38%`), `incident_severity`: `220` (`4.00%`); `1,750` rows with ≥1 NaN → **0 NaNs** after `SimpleImputer` (median for 10 numeric, most frequent for 11 categorical) |
| Currency / text numerics (`claim_amount_requested`) | `825` formatted rows (`15.00%`, e.g., `$` / `INR` / commas) parsed to `float64` with `0` new NaNs |
| Casing & whitespace variants | `policy_type`: `16 → 4` clean categories; `region`: `20 → 5` clean categories (`2,200` cell-level mismatches) |
| Spelling typos (`incident_severity`) | `209` rows corrected (`Moderat`: `120`, `Majro`: `89` → `Moderate`, `Major`) |
| Physically impossible rows dropped | `62` unique rows (`1.13%`): `customer_age` outside `[18, 100]` (`25`), `claim_amount_requested < 0` (`24`), `sum_insured <= 0` (`13`) |
| `sum_insured` 1.5×IQR winsorization | Fences `[0.00, 1,731,305.29]`; `51` upper-tail rows capped (max `14,047,955.68 → 1,731,305.29`) |
| Mixed-format dates (`date_of_claim`) | `1,650 / 5,500` failed naive parsing; robust parser succeeded on **`5,438 / 5,438`** (`2023-01-01` to `2026-04-14`) |
| **Final clean modeling dataset** | **`5,438` rows × `48` predictor features** (`50` total numeric columns incl. both targets) |
| Classification target (`fraud_flag`) | Genuine (`0`): `4,311` (`79.28%`) vs. Fraudulent (`1`): `1,127` (`20.72%`) — **`3.83 : 1` imbalance** |
| Regression target (`claim_settlement_amount`) | Mean `101,873.41`, Median `88,428.49`, Max `481,601.60`, Skewness `0.899` |

---

## Feature Engineering & Encoding

Seven derived features were created without target leakage (excluding `claim_settlement_amount`):
- `days_since_reference` — days between `date_of_claim` and dataset max date (`2026-04-14`, range `0–1,199`)
- `claim_to_sum_insured_ratio` — `claim_amount_requested / (sum_insured + 1)`
- `premium_to_sum_insured_ratio` — `annual_premium / (sum_insured + 1)`
- `claim_per_tenure_year` — `claim_amount_requested / (policy_tenure_years + 1)`
- `severity_delay_risk` — ordinal `incident_severity` (`1–4`) × `days_to_report_claim`
- `claim_amount_x_delay` — `claim_amount_requested * days_to_report_claim`
- `policy_tenure_bin` — 4 quantile bins (`Low`, `Medium`, `High`, `Very High`)

After dropping `policy_id` and one-hot encoding `12` categorical columns (`drop_first=True`), all `48` features are numeric (`int64` / `float64`). Data is split **80/20** (`4,350` train / `1,088` test; stratified for classification).

---

## Verified Model Comparison Tables

### Classification (`fraud_flag`, 80/20 Stratified Split, `n_test = 1,088`, Default Threshold `0.50`)

| Model | Accuracy | Precision | Recall | F1-Score | ROC-AUC |
| :--- | ---: | ---: | ---: | ---: | ---: |
| **Logistic Regression (Balanced)** | 0.6847 | 0.3314 | **0.5156** | **0.4035** | 0.6776 |
| Naive Bayes (`GaussianNB`) | 0.8199 | 0.6559 | 0.2711 | 0.3836 | 0.6388 |
| Soft Voting Ensemble (LR + RF + NB) | 0.8226 | 0.6905 | 0.2578 | 0.3754 | 0.6784 |
| Logistic Regression | 0.8290 | 0.8000 | 0.2311 | 0.3586 | 0.6779 |
| Random Forest (Tuned, `depth=14, n=200`) | **0.8300** | **0.8333** | 0.2222 | 0.3509 | 0.6779 |
| Random Forest (`depth=10, n=300`) | 0.8272 | 0.8033 | 0.2178 | 0.3427 | **0.6843** |
| Decision Tree (`max_depth=6`) | 0.8244 | 0.7833 | 0.2089 | 0.3298 | 0.6305 |
| KNN (`k=5`) | 0.7987 | 0.5455 | 0.1600 | 0.2474 | 0.6155 |

- **Threshold Tuning on Random Forest (Tuned):** Lowering the decision cutoff from `0.50` to **`0.30`** raises Recall from `0.2222` to **`0.3200`** and peaks **F1 at `0.4056`** while keeping **Precision at `0.5538`** (still clearing the `≥ 0.55` bar; `130` claims flagged; Accuracy `0.8061`).
- **Stability & Robustness:** 5-fold CV F1 = **`0.3369 ± 0.0353`**, CV ROC-AUC = **`0.6697 ± 0.0161`**. Across 3 alternate seeds (`1, 2, 3`), test F1 ranged **`[0.3381, 0.3776]`** (original seed `42`: `0.3509`). Synthetic extreme-risk stress test predicted **`fraud_flag = 1`** (`P(fraud=1) = 0.5469`).

### Regression (`claim_settlement_amount`, 80/20 Split, `n_test = 1,088`)

| Model | R² | RMSE | MAE |
| :--- | ---: | ---: | ---: |
| **Random Forest Regressor (Tuned, `depth=8, n=200`)** | **0.7113** | **45,625.27** | **29,986.97** |
| Random Forest Regressor (`depth=12, n=300`) | 0.7024 | 46,322.21 | 30,449.41 |
| Decision Tree Regressor (`max_depth=8`) | 0.6328 | 51,453.88 | 32,741.89 |
| Linear Regression | 0.2521 | 73,427.40 | 52,113.62 |
| KNN Regressor (`k=7`) | 0.1882 | 76,503.34 | 60,642.38 |

### Target Performance Bar Check

| Task | Metric | Target Bar | Best Achieved | Status |
| :--- | :--- | :---: | :---: | :---: |
| Classification | Precision (Fraud=1) | `≥ 0.55` | `0.8333` (`0.5538` at `t=0.30`) | **Met** |
| Classification | Accuracy | `≥ 85%` | `0.8300` | Below stretch bar |
| Classification | ROC-AUC | `≥ 0.82` | `0.6843` | Below stretch bar |
| Regression | R² | `≥ 0.70` | `0.7113` | **Met** |
| Regression | RMSE | `≤ 25,000` | `45,625.27` | Below stretch bar |

---

## Key Risk & Fraud Drivers

- **Fraud Classification (`fraud_flag`):**
  - **`claim_to_sum_insured_ratio`** ranked **#1** across Logistic Regression (`coef = +2.2743`), Decision Tree Gini (`0.6722`), Random Forest (Tuned) Gini (`0.1446`), and test-set Permutation Importance (`0.0236` ROC-AUC drop).
  - **4/5 overlap** between Gini and Permutation top-5 features: `claim_to_sum_insured_ratio`, `sum_insured`, `premium_to_sum_insured_ratio`, and `claim_per_tenure_year` (with `police_report_filed_Yes` #2 on permutation importance at `0.0166` and `claim_amount_requested` #5 on Gini at `0.0492`).
  - Note: Logistic Regression coefficients show `witness_present_Yes` (`-0.2834`) and `police_report_filed_Yes` (`-0.2060`) decrease fraud odds linearly, while `days_to_report_claim` (`+0.1287`) increases fraud odds.
  - Extreme skewness in `claim_to_sum_insured_ratio` drops from **`21.588` to `3.485`** under `np.log1p()`.
- **Settlement Regression (`claim_settlement_amount`):**
  - **`claim_amount_requested`** dominates (`0.7873` Random Forest feature importance), followed by `claim_to_sum_insured_ratio` (`0.0320`), `premium_to_sum_insured_ratio` (`0.0167`), `customer_age` (`0.0156`), and `sum_insured` (`0.0151`).

---

## Setup & Run Instructions

```bash
# 1. Create and activate virtual environment
python -m venv .venv
# Windows (PowerShell)
.venv\Scripts\Activate.ps1
# macOS / Linux
source .venv/bin/activate

# 2. Install locked dependencies
pip install -r requirements.txt

# 3. Launch and inspect the executed solution notebook
jupyter notebook insurance_ML_Project_SOLUTION.ipynb

# 4. Regenerate the Word capstone report
python generate_report.py
```

---

## Deliverables

| File | Description |
| :--- | :--- |
| `insurance_Project_Brief.docx` | Original HCL capstone project brief & target performance bar |
| `insurance_fraud_claims.csv` | Raw synthetic dataset (`5,566` rows × `25` columns) |
| `insurance_ML_Project_QUESTIONS.ipynb` | Starter notebook (`102` guided questions, no solution code) |
| `insurance_ML_Project_SOLUTION.ipynb` | **Fully executed solution notebook** (`239` cells, `102/102` code cells, `0` errors, `22` PNG plots) |
| `best_fraud_classifier.pkl` | Saved tuned `RandomForestClassifier` (`max_depth=14, n_estimators=200`) |
| `best_settlement_regressor.pkl` | Saved tuned `RandomForestRegressor` (`max_depth=8, n_estimators=200`) |
| `generate_report.py` | Reproducible Python script generating the polished Word report |
| `HCL_Insurance_Project_Report.docx` | **6-section executive Word report** with verified tables & charts |
| `requirements.txt` | Pinned Python dependencies for `.venv` |
| `README.md` | This GitHub repository overview and documentation |
