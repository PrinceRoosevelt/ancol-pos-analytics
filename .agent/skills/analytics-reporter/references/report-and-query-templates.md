# Analytics Reporter: Reference Templates & Analytical Recipes

Use these patterns when generating executive BI reports, upgrading `/api/ask-ai` insights, or building new analytics features in SQLite and Python.

---

## 1. Executive BI Report Template (IDR / Retail Decision-Ready)

```markdown
# [Report Title] — Business Intelligence Analysis

## 📊 Executive Summary
- **Primary Finding**: [1-sentence headline with quantified IDR & % YoY/MoM impact]
- **Root Cause Driver**: [Traffic-Driven vs Basket-Driven vs Mix Shift, backed by Struk & ATV numbers]
- **Scope & Data Integrity**: [Period aligned e.g. Jan–Nov MTD Apples-to-Apples | N transactions | 0 Diff verified | Unmapped SKUs: X]

### Immediate Actions Required
1. **High Priority (0–30 Days)**: [Concrete operational fix — e.g., restock top-A SKU / price-mix bundle at specific counter + expected IDR impact]
2. **Medium Priority (30–90 Days)**: [Vendor/category renegotiation, consignment mix adjustment, or peak-hour staffing]
3. **Strategic (90–180 Days)**: [Structural capability — e.g., dynamic high-season playbook or SKU rationalization]

---

## 📈 Driver & Segment Breakdown

### 1. Commercial Decomposition (Revenue = Struk × ATV)
| Metric | Current Period | Baseline (YoY) | Variance (Abs) | Growth (%) | Diagnosis |
|---|---:|---:|---:|---:|---|
| Net Sales | Rp ... | Rp ... | Rp ... | ...% | ... |
| Struk (Transactions) | ... | ... | ... | ...% | ... |
| ATV (Basket Size) | Rp ... | Rp ... | Rp ... | ...% | ... |
| Gross Margin (%) | ...% | ...% | ... bps | - | ... |

### 2. Concentration & Mix Risk (Pareto 80/20)
- **Top Contributors (Class A — 80% Revenue)**: [Top outlets / suppliers / categories]
- **Watchlist / Evaluation**: [Negative YoY drivers & root cause]
- **Model Mix**: Konsinyasi (Rp ... / ...%) vs Dagangan (Rp ... / ...%)

---

## 🎯 Success Measurement
- **Primary KPI Target**: [Exact metric, baseline, target, review cadence]
- **Verification Source**: [`v_sales_analytics` / Dashboard filter state]
```

---

## 2. SQLite Analytical Queries (`sales_data.db` / `v_sales_analytics`)

> **Dialect note**: Always use SQLite syntax (`strftime`, `substr`, `NULLIF`, `CASE WHEN`), **not** PostgreSQL `DATE_TRUNC` or `INTERVAL`.

### A. Apples-to-Apples Monthly YoY with ATV & Growth Status
```sql
WITH active_2026_days AS (
  SELECT DISTINCT substr(tanggal, 6, 5) AS mm_dd
  FROM v_sales_analytics
  WHERE tahun = 2026
),
aligned_sales AS (
  SELECT
    tahun,
    substr(tanggal, 6, 2) AS bulan,
    SUM(net_sales) AS revenue,
    COUNT(DISTINCT outlet || '_' || tanggal || '_' || no_faktur) AS struk,
    SUM(qty) AS total_qty
  FROM v_sales_analytics
  WHERE tahun = 2026
     OR (tahun = 2025 AND substr(tanggal, 6, 5) IN (SELECT mm_dd FROM active_2026_days))
  GROUP BY tahun, substr(tanggal, 6, 2)
),
pivoted AS (
  SELECT
    bulan,
    SUM(CASE WHEN tahun = 2026 THEN revenue ELSE 0 END) AS rev_2026,
    SUM(CASE WHEN tahun = 2025 THEN revenue ELSE 0 END) AS rev_2025,
    SUM(CASE WHEN tahun = 2026 THEN struk ELSE 0 END) AS struk_2026,
    SUM(CASE WHEN tahun = 2025 THEN struk ELSE 0 END) AS struk_2025
  FROM aligned_sales
  GROUP BY bulan
)
SELECT
  bulan,
  rev_2026,
  rev_2025,
  ROUND((rev_2026 - rev_2025) * 100.0 / NULLIF(rev_2025, 0), 2) AS yoy_rev_pct,
  ROUND(rev_2026 * 1.0 / NULLIF(struk_2026, 0), 0) AS atv_2026,
  ROUND(rev_2025 * 1.0 / NULLIF(struk_2025, 0), 0) AS atv_2025,
  CASE
    WHEN rev_2025 = 0 THEN 'No Baseline'
    WHEN rev_2026 > rev_2025 AND (rev_2026 * 1.0 / NULLIF(struk_2026, 0)) > (rev_2025 * 1.0 / NULLIF(struk_2025, 0))
      THEN 'Sejalan Naik / Basket-Supported'
    WHEN rev_2026 > rev_2025 THEN 'Traffic-Driven (ATV Soft)'
    WHEN (rev_2026 * 1.0 / NULLIF(struk_2026, 0)) > (rev_2025 * 1.0 / NULLIF(struk_2025, 0))
      THEN 'Tertekan Traffic'
    ELSE 'Double Pressure'
  END AS driver_status
FROM pivoted
ORDER BY bulan;
```

### B. Pareto 80/20 ABC Concentration Query
```sql
WITH entity_rev AS (
  SELECT
    supplier,
    SUM(net_sales) AS revenue
  FROM v_sales_analytics
  WHERE tahun = 2026
  GROUP BY supplier
),
ranked AS (
  SELECT
    supplier,
    revenue,
    SUM(revenue) OVER () AS total_rev,
    SUM(revenue) OVER (ORDER BY revenue DESC ROWS BETWEEN UNBOUNDED PRECEDING AND CURRENT ROW) AS cum_rev
  FROM entity_rev
)
SELECT
  supplier,
  revenue,
  ROUND(revenue * 100.0 / NULLIF(total_rev, 0), 2) AS share_pct,
  ROUND(cum_rev * 100.0 / NULLIF(total_rev, 0), 2) AS cum_share_pct,
  CASE
    WHEN cum_rev * 1.0 / NULLIF(total_rev, 0) <= 0.80 THEN 'Class A (Core 80%)'
    WHEN cum_rev * 1.0 / NULLIF(total_rev, 0) <= 0.95 THEN 'Class B (Mid 15%)'
    ELSE 'Class C (Long Tail 5%)'
  END AS abc_tier
FROM ranked
ORDER BY revenue DESC;
```

---

## 3. Python Segmentation Recipes

### A. ABC-Velocity SKU Matrix (Immediate Use for Anonymous POS Receipts)
Use on `RAW_SALES` / DataFrame rows to separate high-margin heroes from slow-moving inventory:
```python
import numpy as np
import pandas as pd


def abc_sku_segmentation(df: pd.DataFrame) -> pd.DataFrame:
    """Classify SKUs into Pareto A/B/C tiers with margin and velocity metrics."""
    sku = (
        df.groupby("product", as_index=False)
        .agg(
            revenue=("net_sales", "sum"),
            qty=("qty", "sum"),
            active_days=("tanggal", "nunique"),
        )
        .sort_values("revenue", ascending=False)
    )
    total_rev = sku["revenue"].sum()
    sku["share_pct"] = np.where(total_rev > 0, sku["revenue"] / total_rev * 100, 0.0)
    sku["cum_pct"] = sku["share_pct"].cumsum()
    sku["velocity_per_day"] = sku["qty"] / sku["active_days"].clip(lower=1)
    sku["abc_tier"] = np.select(
        [sku["cum_pct"] <= 80.0, sku["cum_pct"] <= 95.0],
        ["A", "B"],
        default="C",
    )
    return sku
```

### B. RFM Percentile Customer Segmentation (For Future Member / Loyalty ID Data)
> Only use when transaction records contain a reliable `customer_id` / member identifier.
```python
import numpy as np
import pandas as pd


def rfm_segmentation(df: pd.DataFrame) -> pd.DataFrame:
    """Compute percentile-band RFM scores and actionable churn/loyalty segments."""
    ref_date = df["date"].max()
    rfm = df.groupby("customer_id").agg(
        recency=("date", lambda x: (ref_date - x.max()).days),
        frequency=("order_id", "nunique"),
        monetary=("revenue", "sum"),
    )

    def band_score(values: pd.Series, higher_is_better: bool = True) -> pd.Series:
        pct = values.rank(method="average", pct=True)
        band = np.ceil(pct * 5).clip(1, 5).astype(int)
        return band if higher_is_better else 6 - band

    rfm["r_score"] = band_score(rfm["recency"], higher_is_better=False)
    rfm["f_score"] = band_score(rfm["frequency"])
    rfm["m_score"] = band_score(rfm["monetary"])
    rfm["rfm_score"] = (
        rfm["r_score"].astype(str) + rfm["f_score"].astype(str) + rfm["m_score"].astype(str)
    )

    def label_segment(row: pd.Series) -> str:
        code = row["rfm_score"]
        if code in {"555", "554", "544", "545", "454", "455", "445"}:
            return "Champions"
        if code in {"543", "444", "435", "355", "354", "345", "344", "335"}:
            return "Loyal Customers"
        if code in {"553", "551", "552", "541", "542", "533", "532", "531", "452", "451"}:
            return "Potential Loyalists"
        if code in {"512", "511", "422", "421", "412", "411", "311"}:
            return "New Customers"
        if row["r_score"] <= 2 and row["f_score"] == 5:
            return "Cannot Lose Them"
        if row["r_score"] <= 2 and row["f_score"] in (3, 4):
            return "At Risk"
        return "Others"

    rfm["segment"] = rfm.apply(label_segment, axis=1)
    return rfm
```
