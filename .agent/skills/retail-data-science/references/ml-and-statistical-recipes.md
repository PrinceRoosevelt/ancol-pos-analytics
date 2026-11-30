# Retail Data Science: Production Recipes (SQLite + Python)

Lightweight, zero-bloat recipes tailored to `sales_data.db` (`v_sales_analytics`) using standard scientific Python (`pandas`, `numpy`, `scipy`).

---

## 1. Market Basket Analysis (Receipt Co-Occurrence & Lift)

Works directly on `v_sales_analytics` where a receipt is uniquely keyed by `outlet || '_' || tanggal || '_' || no_faktur`.

```python
from collections import Counter
from itertools import combinations
import sqlite3
import pandas as pd


def compute_market_basket_rules(
    db_path: str,
    year: int = 2026,
    min_pair_count: int = 15,
    min_lift: float = 1.2,
    top_n: int = 20,
) -> pd.DataFrame:
    """Mine SKU co-occurrence pairs within single POS invoices and rank by Lift."""
    conn = sqlite3.connect(db_path)
    query = """
        SELECT
            outlet || '_' || tanggal || '_' || no_faktur AS receipt_id,
            nama_barang AS item
        FROM v_sales_analytics
        WHERE tahun = ?
          AND qty > 0
          AND net_sales > 0
    """
    df = pd.read_sql_query(query, conn, params=(year,))
    conn.close()

    # Deduplicate items inside the same receipt so quantities don't inflate support
    baskets = df.drop_duplicates().groupby("receipt_id")["item"].apply(list)
    total_baskets = len(baskets)
    if total_baskets == 0:
        return pd.DataFrame()

    item_counts = Counter()
    pair_counts = Counter()
    for items in baskets:
        unique_items = sorted(set(items))
        for it in unique_items:
            item_counts[it] += 1
        if len(unique_items) >= 2:
            for a, b in combinations(unique_items, 2):
                pair_counts[(a, b)] += 1

    rows = []
    for (a, b), count_ab in pair_counts.items():
        if count_ab < min_pair_count:
            continue
        sup_a = item_counts[a] / total_baskets
        sup_b = item_counts[b] / total_baskets
        sup_ab = count_ab / total_baskets
        lift = sup_ab / (sup_a * sup_b)
        if lift < min_lift:
            continue
        rows.append(
            {
                "item_a": a,
                "item_b": b,
                "pair_invoices": count_ab,
                "support_pct": round(sup_ab * 100, 2),
                "conf_a_to_b_pct": round((count_ab / item_counts[a]) * 100, 1),
                "conf_b_to_a_pct": round((count_ab / item_counts[b]) * 100, 1),
                "lift": round(lift, 2),
            }
        )

    res = pd.DataFrame(rows)
    if res.empty:
        return res
    return res.sort_values(["lift", "pair_invoices"], ascending=[False, False]).head(top_n)
```

---

## 2. Calendar-Aware Demand Forecast & Chronological Backtest

Respects Ancol park dynamics (**Weekday vs Weekend vs Holiday**) and validates chronologically with **WAPE** (`SUM(|y - yhat|) / SUM(|y|)`), which handles low-volume days far more stably than raw MAPE.

```python
import numpy as np
import pandas as pd


def seasonal_weekday_forecast(
    daily_df: pd.DataFrame,
    horizon_days: int = 14,
    holdout_days: int = 14,
) -> dict:
    """
    Forecast daily revenue using recent baseline + weekday/weekend multiplier,
    validated chronologically on the latest holdout_days.
    daily_df columns: ['tanggal' (datetime), 'net_sales' (float), 'is_holiday' (bool)]
    """
    df = daily_df.sort_values("tanggal").copy()
    df["dow"] = df["tanggal"].dt.dayofweek  # 0=Mon .. 6=Sun

    train = df.iloc[:-holdout_days].copy()
    test = df.iloc[-holdout_days:].copy()

    # Non-holiday baseline by day-of-week + overall holiday uplift ratio
    non_hol = train[~train["is_holiday"]]
    global_mean = max(non_hol["net_sales"].mean(), 1.0)
    dow_mult = (non_hol.groupby("dow")["net_sales"].mean() / global_mean).to_dict()

    hol_rows = train[train["is_holiday"]]
    hol_mult = (hol_rows["net_sales"].mean() / global_mean) if len(hol_rows) >= 2 else 1.5

    # Recent trailing level (last 28 days normalized by dow/holiday multiplier)
    recent = train.tail(28).copy()
    recent["mult"] = np.where(
        recent["is_holiday"], hol_mult, recent["dow"].map(dow_mult).fillna(1.0)
    )
    base_level = (recent["net_sales"] / recent["mult"].clip(lower=0.1)).median()

    def predict(frame: pd.DataFrame) -> np.ndarray:
        mult = np.where(
            frame["is_holiday"], hol_mult, frame["dow"].map(dow_mult).fillna(1.0)
        )
        return base_level * mult

    test["pred"] = predict(test)
    wape = np.abs(test["net_sales"] - test["pred"]).sum() / max(test["net_sales"].sum(), 1.0)
    resid_std = (test["net_sales"] - test["pred"]).std(ddof=1)

    return {
        "base_level_idr": float(base_level),
        "backtest_wape_pct": round(float(wape) * 100, 2),
        "resid_std_idr": float(0.0 if np.isnan(resid_std) else resid_std),
        "dow_multipliers": dow_mult,
        "holiday_multiplier": round(float(hol_mult), 2),
    }
```

---

## 3. Dynamic Safety Stock & Reorder Point (ROP)

```python
import numpy as np
import pandas as pd


def calculate_safety_stock_rop(
    daily_sku_df: pd.DataFrame,
    lead_time_days: int = 7,
    service_z: float = 1.65,  # 1.65 = ~95% service level (Class A), 1.28 = ~90% (Class B)
) -> pd.DataFrame:
    """
    Compute Average Daily Demand, Demand Volatility, Safety Stock, and Reorder Point.
    daily_sku_df columns: ['sku', 'tanggal', 'qty'] (zero-filled across open park days)
    """
    stats = daily_sku_df.groupby("sku", as_index=False).agg(
        avg_daily_qty=("qty", "mean"),
        std_daily_qty=("qty", "std"),
        total_qty=("qty", "sum"),
    )
    stats["std_daily_qty"] = stats["std_daily_qty"].fillna(0.0)
    stats["safety_stock"] = np.ceil(service_z * stats["std_daily_qty"] * np.sqrt(lead_time_days))
    stats["reorder_point"] = np.ceil((stats["avg_daily_qty"] * lead_time_days) + stats["safety_stock"])
    return stats.sort_values("total_qty", ascending=False)
```

---

## 4. Event / Promo Causal Uplift (`Difference-in-Differences`)

Use to isolate real promo/event effect vs natural seasonal drift.

```python
import numpy as np
import pandas as pd
from scipy import stats


def difference_in_differences_uplift(
    df: pd.DataFrame,
    group_col: str,
    treat_val: str,
    post_col: str,
    metric_col: str = "net_sales",
) -> dict:
    """
    Estimate causal DiD uplift between treatment and control outlets/categories across pre & post periods.
    """
    t_pre = df[(df[group_col] == treat_val) & (~df[post_col])][metric_col]
    t_post = df[(df[group_col] == treat_val) & (df[post_col])][metric_col]
    c_pre = df[(df[group_col] != treat_val) & (~df[post_col])][metric_col]
    c_post = df[(df[group_col] != treat_val) & (df[post_col])][metric_col]

    treat_diff = t_post.mean() - t_pre.mean()
    ctrl_diff = c_post.mean() - c_pre.mean()
    did_estimate = treat_diff - ctrl_diff

    # Standard error of difference-in-differences under independent group means
    se = np.sqrt(
        t_post.var(ddof=1) / max(len(t_post), 1)
        + t_pre.var(ddof=1) / max(len(t_pre), 1)
        + c_post.var(ddof=1) / max(len(c_post), 1)
        + c_pre.var(ddof=1) / max(len(c_pre), 1)
    )
    z_stat = did_estimate / se if se > 0 else 0.0
    p_value = 2 * (1 - stats.norm.cdf(abs(z_stat)))

    return {
        "treatment_delta": float(treat_diff),
        "control_delta": float(ctrl_diff),
        "net_causal_uplift": float(did_estimate),
        "ci_95_low": float(did_estimate - 1.96 * se),
        "ci_95_high": float(did_estimate + 1.96 * se),
        "p_value": round(float(p_value), 4),
        "significant_at_5pct": bool(p_value < 0.05),
    }
```
