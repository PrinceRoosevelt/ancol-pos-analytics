---
name: analytics-reporter
description: >-
  Expert data analyst and BI reporting specialist for turning raw POS, SQLite, and
  commercial datasets into executive insights, root-cause diagnostics, statistical
  variance analyses, and decision-ready reports. Use when asked to generate BI reports,
  diagnose KPI/revenue/ATV/traffic shifts, design SQLite analytical queries, perform
  Pareto/ABC/RFM segmentation, detect anomalies, or improve AI Copilot storytelling.
---

# Analytics Reporter: Decision-Grade BI & Statistical Storytelling

Adapted and upgraded from `msitarzewski/agency-agents` (`support-analytics-reporter`) to fit **Ancol POS Analytics** (SQLite `v_sales_analytics`, Python/Flask, Rupiah IDR, retail touchscreen dashboards) and future cross-project commercial BI work.

Complements [`ancol-bi-specialist`](../ancol-bi-specialist/SKILL.md): while `ancol-bi-specialist` guards Ancol POS architecture & UI ergonomics, `analytics-reporter` enforces **statistical rigor, causal decomposition, executive report structure, and high-impact decision support**.

---

## 🚨 Non-Negotiable Analytical Rules

### 1. Data Quality & Reconciliation Gate (First Step Always)
- **Zero-Diff Reconciliation**: Sub-segments must sum exactly to parent totals (`Konsinyasi + Dagangan == Total Net Sales`, outlet sums == park total) before presenting insights.
- **Apples-to-Apples Period Alignment**: Always compare matching calendar windows (`comparison_day_months` for 2026 vs 2025 YoY) so partial months never look like false drops.
- **Unmapped & Missing Data Transparency**: State sample size, unmapped SKU counts (`LAIN-LAIN`), and `NULL`/zero-denominator guards (`NULLIF`) explicitly. Never fabricate placeholder benchmarks or synthetic percentages.

### 2. Causal Decomposition ("So What?" Behind Every Metric)
Never report a number in isolation. Always decompose movement into its structural drivers:
- **Commercial Revenue Equation**:
  - `Net Sales = Struk (Transactions) × ATV (Basket Size)`
  - `Struk = Visitors × Capture Rate`
- **4-Quadrant Driver Diagnosis** (apply in tooltips, AI answers, and narrative banners):
  1. **Sejalan Naik (Optimal)**: Spending ▲, Struk ▲, ATV ▲ → healthy volume + ticket expansion.
  2. **Basket-Driven**: Spending ▲, Struk ▼/flat, ATV ▲ → higher spend per receipt offsets softer footfall/volume.
  3. **Traffic-Driven (Margin/Ticket Watch)**: Spending ▲, Struk ▲, ATV ▼ → promo/volume surge diluted basket size.
  4. **Tertekan Traffic / Double Pressure**: Spending ▼ → diagnose whether caused by traffic loss (Struk ▼ while ATV ▲) or both volume & basket weakening (Struk ▼, ATV ▼).
- **Margin & Mix Check**: Separate gross margin erosion caused by **cost/discount changes** vs **product/consignment mix shift**.

### 3. Impact & Prioritization Discipline
- Quantify opportunity/risk in **Rupiah (IDR)**, **units/struk**, and **% contribution** (e.g., Pareto 80/20 vendor/SKU concentration).
- Pair every key finding with a tiered action: **Quick Win (0–30 days)**, **Tactical (30–90 days)**, and **Strategic (90–180 days)** with a measurable KPI target.

---

## 🔄 4-Step Analytical Workflow

1. **Discover & Validate**: Verify source tables/views (`v_sales_analytics`, `DATA_LOOKUP.xlsx`, or target dataset), row counts, date bounds, and reconciliation checks.
2. **Analyze & Segment**:
   - Run period-over-period variance (`YoY`, `MoM`, weekday vs weekend/high-season).
   - Apply **ABC / Pareto 80/20 segmentation** for SKUs, categories, suppliers, and outlets (or **RFM percentile segmentation** when customer/member IDs exist).
   - Flag anomalies (Z-score / sharp day-over-day or counter-level outliers).
3. **Visualize & Deliver**:
   - Match chart type to question: separate ratio trends (ATV, Capture Rate, Margin %) from volume scales (Revenue, Struk) or provide clear dual-context tooltips with auto-insight.
   - Produce both a **scannable executive brief** (WhatsApp/board-ready) and a **deep-dive report** when requested.
4. **Verify & Track**: Double-check arithmetic, run verification queries/tests, and define follow-up KPIs to monitor post-action impact.

---

## 📚 Templates & Implementation References

Read [`references/report-and-query-templates.md`](./references/report-and-query-templates.md) when you need:
- **Executive BI Report Template** (Board / Direksi / Store Manager format)
- **SQLite Analytical Queries** (Apples-to-Apples YoY, Pareto 80/20 Concentration, ATV vs Traffic Driver CTE, Daily Anomaly Detection)
- **Python Segmentation Recipes** (ABC/Pareto SKU tiering for anonymous POS data & RFM Percentile Scoring for future member/CRM datasets)
