---
name: retail-data-science
description: >-
  Applied retail data science, statistical modeling, and predictive optimization specialist.
  Use when asked to perform market basket analysis (receipt cross-sell & bundling),
  time-series demand forecasting & seasonality modeling, safety stock / reorder point
  inventory optimization, promo/event causal uplift (Difference-in-Differences), or
  statistical hypothesis testing and outlier detection on POS/SQLite datasets.
---

# Retail Data Science: Predictive Modeling & Optimization

Distilled and tailored from `wshobson/agents` (`machine-learning-ops/data-scientist`) to deliver **high-impact predictive and prescriptive analytics** on retail POS datasets (`sales_data.db`, `v_sales_analytics`, `DATA_LOOKUP.xlsx`) without unnecessary MLOps bloat.

Clear separation of duties:
- [`ancol-bi-specialist`](../ancol-bi-specialist/SKILL.md) → Dashboard architecture, SQLite/JS engine, touchscreen UX.
- [`analytics-reporter`](../analytics-reporter/SKILL.md) → Executive BI reporting, YoY variance, Pareto/ABC & RFM insights.
- **`retail-data-science` (this skill)** → Predictive forecasting, receipt-level bundling, stock optimization, and causal impact modeling.

---

## 🚨 Non-Negotiable Modeling & Statistical Guardrails

1. **Zero Data Leakage & Honest Backtesting**:
   - Time-series forecasts MUST use **chronological holdout / walk-forward validation** (never random train/test shuffles).
   - Always report error (**WAPE / MAPE / MAE**) alongside a **Seasonal Naive Baseline** (e.g., matching day-of-week / YoY period) to prove the model actually adds value.
2. **Minimum Sample & Significance Gate**:
   - Market basket rules require minimum invoice support count (e.g., `>= 15` receipts or configurable threshold) and `Lift > 1.2` before recommending bundles — reject spurious one-off coincidences.
   - Promo/event lift evaluations must state sample sizes (`n`), confidence intervals, or p-values and account for weekday/holiday seasonality.
3. **Commercial Actionability First**:
   - Translate every mathematical output into commercial units: **suggested bundle & price anchor (IDR)**, **reorder point (units & days of cover)**, or **projected revenue range (IDR P10–P90)**.
   - Prefer fast, interpretable methods (`SQLite CTE + NumPy/Pandas/SciPy/Statsmodels`) that run in milliseconds/seconds over opaque heavy pipelines unless dataset complexity requires gradient boosting.

---

## 🎯 4 Core Retail Data Science Capabilities

### 1. Market Basket Analysis (Receipt Co-Occurrence & Bundling)
- Group POS line items by unique receipt (`outlet || '_' || tanggal || '_' || no_faktur`) from `v_sales_analytics`.
- Compute **Support**, **Confidence**, and **Lift** for SKU pairs & category pairs within the same park/outlet (`DUFAN`, `SEAWORLD`, `SAMUDRA`, `ATLANTIS`).
- Output top cross-sell pairs (`Lift >= 1.2`) and high-margin attachment bundles for cashier upselling.

### 2. Time-Series Demand Forecasting & Seasonality Decomposition
- Decompose daily/hourly POS revenue and receipt volume into **Trend × Day-of-Week × Holiday/High-Season Factor**.
- Account explicitly for Indonesian holiday calendars (`hari libur nasional`, `cuti bersama`, school breaks) and weather/weekend effects.
- Always emit point forecasts plus **80% / 95% prediction bands** for realistic store target planning.

### 3. Inventory Velocity & Safety Stock Optimization
- Combine daily unit velocity (`qty / active_days`) and demand standard deviation (`σ_daily`) across active periods:
  - `Safety Stock = Z × σ_daily × √Lead_Time_Days` (`Z = 1.65` for 95% service level Class A SKUs, `1.28` for 90% Class B).
  - `Reorder Point (ROP) = (Avg_Daily_Qty × Lead_Time_Days) + Safety Stock`.
- Flag high-velocity Class A SKUs at risk of stockout and slow-moving/dead stock tying up working capital.

### 4. Causal Impact & Event/Promo Uplift (`Difference-in-Differences`)
- Measure true incremental lift of an Ancol event, thematic merch launch, or discount campaign by comparing `(Treatment Post - Treatment Pre)` minus `(Control Post - Control Pre)` on matched weekdays/outlets.
- Separate **organic seasonal traffic surge** from **actual conversion or basket-size uplift**.

---

## 🔄 5-Step Modeling Workflow

1. **Frame Business Decision**: Define exact target KPI, decision owner (Direksi / Merchandising / Store Manager), and action threshold.
2. **Extract & Clean via SQLite**: Filter anomalies, verify 0 Diff against dashboard totals, and build clean feature/invoice frames.
3. **Baseline + Model**: Build simple seasonal/statistical baseline first, then fit target algorithm (Co-occurrence, Seasonal Regression/ETS, ROP, DiD).
4. **Validate Rigorously**: Run chronological backtest or statistical test; inspect residuals and edge cases (zero-sales days, partial months).
5. **Ship Decision Output**: Present table/chart + concrete commercial recommendation in IDR and units.

---

## 📚 Code & Query Recipes

Read [`references/ml-and-statistical-recipes.md`](./references/ml-and-statistical-recipes.md) when implementing:
- **SQLite + Python Market Basket & Lift Engine** (lightweight, zero extra dependency)
- **Seasonal Calendar Demand Forecast & Backtest (WAPE)**
- **Safety Stock & Reorder Point Calculator**
- **Difference-in-Differences (DiD) Event Uplift Test**
