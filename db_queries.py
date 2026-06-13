"""
db_queries.py — Stonecutter PPC Update Generator
Pulls all PPC metrics from analytics.reporting_amazon_product_performance.
Returns a data dict matching the structure expected by generate_narrative / create_pptx.
"""

import os
import calendar
from datetime import date, timedelta

import pandas as pd
import pyodbc


# ---------------------------------------------------------------------------
# Connection
# ---------------------------------------------------------------------------

def get_connection(conn_str: str = None):
    cs = conn_str or os.environ.get("STONECUTTER_DB_CONN", "")
    if not cs:
        raise ValueError(
            "No DB connection string found. "
            "Set the STONECUTTER_DB_CONN env var or enter it in the sidebar."
        )
    return pyodbc.connect(cs, timeout=30)


# ---------------------------------------------------------------------------
# Account list
# ---------------------------------------------------------------------------

def get_accounts(conn) -> list[dict]:
    """
    Returns distinct client_name + country_code combos from the analytics table
    that have recent data. Each dict has keys: name, client_name, country_code.
    'name' is the display label shown in the app dropdown.
    """
    sql = """
    SELECT client_name, country_code, COUNT(*) AS rows
    FROM analytics.reporting_amazon_product_performance
    WHERE date >= DATEADD(month, -2, GETDATE())
    GROUP BY client_name, country_code
    HAVING COUNT(*) > 10
    ORDER BY client_name, country_code
    """
    df = pd.read_sql(sql, conn)
    records = []
    for _, row in df.iterrows():
        label = row["client_name"]
        if row["country_code"] != "US":
            label = f"{row['client_name']} ({row['country_code']})"
        records.append({
            "name":         label,
            "client_name":  row["client_name"],
            "country_code": row["country_code"],
        })
    return records


# ---------------------------------------------------------------------------
# Main data loader
# ---------------------------------------------------------------------------

def load_ppc_data(conn, client_name: str, country_code: str, report_date: date) -> dict:
    """
    Pulls all PPC metrics from analytics.reporting_amazon_product_performance.
    Returns a dict with keys: sales, tacos, roas, products.

    Branded metrics come from analytics.fact_amazon_ads_all (campaign-level,
    uses campaignName LIKE '%brand%' for detection).
    """

    # ── Date helpers ────────────────────────────────────────────────────────
    month_start   = report_date.replace(day=1)
    prior_end     = month_start - timedelta(days=1)
    prior_start   = prior_end.replace(day=1)
    days_elapsed  = (report_date - month_start).days + 1
    days_in_month = calendar.monthrange(report_date.year, report_date.month)[1]
    days_in_prior = calendar.monthrange(prior_start.year, prior_start.month)[1]
    prior_same_end = min(
        prior_start + timedelta(days=days_elapsed - 1),
        prior_end
    )

    ms  = month_start.strftime("%Y-%m-%d")
    rd  = report_date.strftime("%Y-%m-%d")
    ps  = prior_start.strftime("%Y-%m-%d")
    pe  = prior_end.strftime("%Y-%m-%d")
    pse = prior_same_end.strftime("%Y-%m-%d")

    # ── 1. Account-level rollup ──────────────────────────────────────────────
    # All metrics summed across all ASINs for the account.
    rollup_sql = f"""
    SELECT
        -- Gross sales
        SUM(CASE WHEN date >= '{ms}' AND date <= '{rd}' THEN product_revenue_usd ELSE 0 END)
            AS mtd_sales,
        SUM(CASE WHEN date >= '{ps}' AND date <= '{pse}' THEN product_revenue_usd ELSE 0 END)
            AS prior_same_sales,
        SUM(CASE WHEN date >= '{ps}' AND date <= '{pe}' THEN product_revenue_usd ELSE 0 END)
            AS prior_full_sales,

        -- Ad spend
        SUM(CASE WHEN date >= '{ms}' AND date <= '{rd}' THEN ad_spend_usd ELSE 0 END)
            AS mtd_spend,
        SUM(CASE WHEN date >= '{ps}' AND date <= '{pe}' THEN ad_spend_usd ELSE 0 END)
            AS prior_spend,

        -- Ad sales
        SUM(CASE WHEN date >= '{ms}' AND date <= '{rd}' THEN ad_sales_usd ELSE 0 END)
            AS mtd_ad_sales,
        SUM(CASE WHEN date >= '{ps}' AND date <= '{pe}' THEN ad_sales_usd ELSE 0 END)
            AS prior_ad_sales,

        -- Days with data (for daily avg)
        COUNT(DISTINCT CASE WHEN date >= '{ms}' AND date <= '{rd}' THEN date END)
            AS mtd_days,
        COUNT(DISTINCT CASE WHEN date >= '{ps}' AND date <= '{pe}' THEN date END)
            AS prior_days
    FROM analytics.reporting_amazon_product_performance
    WHERE client_name = ?
      AND country_code = ?
      AND date >= '{ps}' AND date <= '{rd}'
    """
    rollup = pd.read_sql(rollup_sql, conn, params=[client_name, country_code]).iloc[0]

    mtd_sales        = float(rollup["mtd_sales"] or 0)
    prior_same_sales = float(rollup["prior_same_sales"] or 0)
    prior_full_sales = float(rollup["prior_full_sales"] or 0)
    mtd_spend        = float(rollup["mtd_spend"] or 0)
    prior_spend      = float(rollup["prior_spend"] or 0)
    mtd_ad_sales     = float(rollup["mtd_ad_sales"] or 0)
    prior_ad_sales   = float(rollup["prior_ad_sales"] or 0)
    mtd_days         = int(rollup["mtd_days"] or days_elapsed)
    prior_days_act   = int(rollup["prior_days"] or days_in_prior)

    # ── 2. Branded split (raw SP + SB tables via account_id, campaignName LIKE '%brand%') ──
    # fact_amazon_ads_all has no campaign dimension, so we use raw tables here.
    branded_sql = f"""
    SELECT
        SUM(CASE WHEN date >= '{ms}' AND date <= '{rd}' AND is_branded = 1 THEN cost ELSE 0 END)
            AS mtd_branded_spend,
        SUM(CASE WHEN date >= '{ms}' AND date <= '{rd}' AND is_branded = 1 THEN ad_sales ELSE 0 END)
            AS mtd_branded_sales,
        SUM(CASE WHEN date >= '{ps}' AND date <= '{pe}' AND is_branded = 1 THEN cost ELSE 0 END)
            AS prior_branded_spend,
        SUM(CASE WHEN date >= '{ps}' AND date <= '{pe}' AND is_branded = 1 THEN ad_sales ELSE 0 END)
            AS prior_branded_sales
    FROM (
        SELECT date, cost, sales14d AS ad_sales,
               CASE WHEN LOWER(campaignName) LIKE '%brand%' THEN 1 ELSE 0 END AS is_branded
        FROM amazon_advertising_sponsored_products
        WHERE account_id IN (
            SELECT account_id FROM account_setup
            WHERE name LIKE ? AND status = 1
        )
        AND report_type = 1
        AND date >= '{ps}' AND date <= '{rd}'

        UNION ALL

        SELECT date, cost, attributedSales14d AS ad_sales,
               CASE WHEN LOWER(campaignName) LIKE '%brand%' THEN 1 ELSE 0 END AS is_branded
        FROM amazon_advertising_sponsored_brands
        WHERE account_id IN (
            SELECT account_id FROM account_setup
            WHERE name LIKE ? AND status = 1
        )
        AND report_type = 1
        AND date >= '{ps}' AND date <= '{rd}'
    ) b
    """
    # Match account_setup.name to client_name — e.g. "JSHealth%" matches "JSHealth US"
    name_pattern = f"{client_name}%"
    try:
        branded = pd.read_sql(branded_sql, conn, params=[name_pattern, name_pattern]).iloc[0]
        mtd_branded_spend   = float(branded["mtd_branded_spend"] or 0)
        mtd_branded_sales   = float(branded["mtd_branded_sales"] or 0)
        prior_branded_spend = float(branded["prior_branded_spend"] or 0)
        prior_branded_sales = float(branded["prior_branded_sales"] or 0)
    except Exception:
        mtd_branded_spend = mtd_branded_sales = prior_branded_spend = prior_branded_sales = 0.0

    # ── 3. Derived metrics ───────────────────────────────────────────────────
    sales_vs_prior_pct = (mtd_sales / prior_same_sales - 1) * 100 if prior_same_sales > 0 else 0.0
    sales_pacing       = mtd_sales / mtd_days * days_in_month if mtd_days > 0 else 0.0

    mtd_roas   = mtd_ad_sales   / mtd_spend   if mtd_spend   > 0 else 0.0
    prior_roas = prior_ad_sales / prior_spend if prior_spend > 0 else 0.0

    branded_roas_mtd   = mtd_branded_sales   / mtd_branded_spend   if mtd_branded_spend   > 0 else 0.0
    branded_roas_prior = prior_branded_sales / prior_branded_spend if prior_branded_spend > 0 else 0.0
    branded_pct        = mtd_branded_spend   / mtd_spend * 100      if mtd_spend           > 0 else 0.0

    tacos_mtd   = mtd_spend   / mtd_sales        * 100 if mtd_sales        > 0 else 0.0
    tacos_prior = prior_spend / prior_full_sales  * 100 if prior_full_sales > 0 else 0.0

    daily_spend       = mtd_spend   / mtd_days      if mtd_days      > 0 else 0.0
    prior_daily_spend = prior_spend / prior_days_act if prior_days_act > 0 else 0.0
    spend_pacing      = daily_spend * days_in_month
    spend_mm_pct      = (spend_pacing / prior_spend - 1) * 100 if prior_spend > 0 else 0.0

    # ── 4. Product performance ───────────────────────────────────────────────
    # Grouped by parent_group (falls back to product_name if null).
    products_sql = f"""
    SELECT
        COALESCE(NULLIF(parent_group, ''), product_name) AS product_name,
        SUM(CASE WHEN date >= '{ms}' AND date <= '{rd}' THEN ad_spend_usd ELSE 0 END)
            AS mtd_cost,
        SUM(CASE WHEN date >= '{ms}' AND date <= '{rd}' THEN ad_sales_usd ELSE 0 END)
            AS mtd_ad_sales,
        SUM(CASE WHEN date >= '{ps}' AND date <= '{pe}' THEN ad_spend_usd ELSE 0 END)
            AS prior_cost,
        SUM(CASE WHEN date >= '{ps}' AND date <= '{pe}' THEN ad_sales_usd ELSE 0 END)
            AS prior_ad_sales
    FROM analytics.reporting_amazon_product_performance
    WHERE client_name = ?
      AND country_code = ?
      AND date >= '{ps}' AND date <= '{rd}'
    GROUP BY COALESCE(NULLIF(parent_group, ''), product_name)
    HAVING SUM(CASE WHEN date >= '{ms}' AND date <= '{rd}' THEN ad_spend_usd ELSE 0 END) > 50
    ORDER BY mtd_cost DESC
    """
    prod_df = pd.read_sql(products_sql, conn, params=[client_name, country_code])

    products = []
    for _, row in prod_df.head(8).iterrows():
        p_mtd_cost  = float(row["mtd_cost"] or 0)
        p_mtd_sales = float(row["mtd_ad_sales"] or 0)
        p_pri_cost  = float(row["prior_cost"] or 0)
        p_pri_sales = float(row["prior_ad_sales"] or 0)

        p_roas_mtd   = round(p_mtd_sales / p_mtd_cost,  2) if p_mtd_cost  > 0 else 0.0
        p_roas_prior = round(p_pri_sales / p_pri_cost,  2) if p_pri_cost  > 0 else 0.0
        p_mm_pct     = round((p_roas_mtd / p_roas_prior - 1) * 100, 1) if p_roas_prior > 0 else 0.0
        p_mm_str     = f"{'+' if p_mm_pct >= 0 else ''}{p_mm_pct:.0f}%"

        products.append({
            "name":      str(row["product_name"]),
            "roas_mtd":  str(p_roas_mtd),
            "mm_change": p_mm_str,
            "drivers":   "",
        })

    # ── Assemble ─────────────────────────────────────────────────────────────
    return {
        "sales": {
            "mtd":          round(mtd_sales),
            "vs_prior_pct": round(sales_vs_prior_pct, 1),
            "pacing":       round(sales_pacing),
            "notes":        "",
        },
        "tacos": {
            "mtd_pct":             round(tacos_mtd, 1),
            "prior_pct":           round(tacos_prior, 1),
            "target_max_pct":      40.0,
            "daily_spend":         round(daily_spend),
            "prior_daily_spend":   round(prior_daily_spend),
            "spend_pacing":        round(spend_pacing),
            "prior_month_spend":   round(prior_spend),
            "spend_mm_change_pct": round(spend_mm_pct, 1),
            "notes":               "",
        },
        "roas": {
            "mtd":                  round(mtd_roas, 2),
            "prior":                round(prior_roas, 2),
            "floor_target":         1.50,
            "branded_mtd":          round(branded_roas_mtd, 2),
            "branded_prior":        round(branded_roas_prior, 2),
            "branded_pct_of_spend": round(branded_pct, 1),
            "branded_spend":        round(mtd_branded_spend),
            "notes":                "",
        },
        "products": products,
    }
