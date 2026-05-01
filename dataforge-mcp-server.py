"""
DataForge MCP Server
Generates sample data with mandatory financial dimensions and a 3-year monthly date spine.
Deploy to any platform that supports Python + HTTP (Render, Railway, Cloud Run, etc.)
"""

import random
import json
import csv
import io
from datetime import date
from typing import Literal, Optional

from fastmcp import FastMCP

mcp = FastMCP(name="DataForge", instructions=(
    "DataForge generates realistic sample datasets for any use case. "
    "Every dataset always includes: account, profit_center, cost_center, version dimensions "
    "plus a 3-year monthly date spine. Supports up to 5,000 rows. "
    "Output formats: json, csv, or a markdown table preview."
))

# ── Dimension pools ────────────────────────────────────────────────────────────

ACCOUNTS = [
    "4000-Revenue", "4100-Service Revenue", "4200-Product Revenue", "4300-Other Income",
    "5000-COGS", "5100-Direct Labor", "5200-Materials", "5300-Overhead",
    "6000-OpEx", "6100-Salaries", "6200-Marketing", "6300-R&D", "6400-G&A",
    "7000-Depreciation", "7100-Amortization", "8000-Interest Expense", "8100-Tax Expense",
    "9000-Net Income",
]
PROFIT_CENTERS = [
    "PC-100 North America", "PC-200 EMEA", "PC-300 APAC", "PC-400 LATAM",
    "PC-500 Enterprise", "PC-600 SMB", "PC-700 Consumer", "PC-800 Government",
]
COST_CENTERS = [
    "CC-1010 Engineering", "CC-1020 Product", "CC-1030 Design",
    "CC-2010 Sales", "CC-2020 Marketing", "CC-2030 Partnerships",
    "CC-3010 Finance", "CC-3020 Legal", "CC-3030 HR",
    "CC-4010 IT", "CC-4020 Facilities", "CC-4030 Security",
    "CC-5010 Operations", "CC-5020 Supply Chain", "CC-5030 Customer Success",
]
VERSIONS = ["Actual", "Budget", "Forecast", "Revised Forecast", "Prior Year"]

LOCALE_CURRENCY = {
    "en-US": "USD", "en-GB": "GBP", "fr-FR": "EUR",
    "de-DE": "EUR", "ja-JP": "JPY", "es-ES": "EUR",
}

MONTHS = ["Jan","Feb","Mar","Apr","May","Jun","Jul","Aug","Sep","Oct","Nov","Dec"]


def build_date_spine(base_year: int) -> list[dict]:
    spine = []
    for y in range(base_year, base_year + 3):
        for m in range(1, 13):
            spine.append({
                "fiscal_year": y,
                "period": f"{y}-{m:02d}",
                "period_label": f"{MONTHS[m-1]} {y}",
                "quarter": f"Q{(m-1)//3 + 1} {y}",
            })
    return spine  # 36 entries


def seeded_rand(seed: int):
    rng = random.Random(seed)
    return rng


def maybe_null(value, null_rate: float, rng: random.Random):
    if null_rate > 0 and rng.random() * 100 < null_rate:
        return None
    return value


def generate_rows(
    use_case: str,
    rows: int,
    locale: str,
    null_rate: float,
    seed: int,
    include_id: bool,
) -> list[dict]:
    rng = seeded_rand(seed)
    currency = LOCALE_CURRENCY.get(locale, "USD")
    current_year = date.today().year
    base_year = current_year - 2
    date_spine = build_date_spine(base_year)
    uc = use_case.lower()
    result = []

    for i in range(rows):
        period = rng.choice(date_spine)
        row: dict = {}
        if include_id:
            row["id"] = i + 1

        # Always-present time dims
        row["fiscal_year"] = period["fiscal_year"]
        row["period"] = period["period"]
        row["period_label"] = period["period_label"]
        row["quarter"] = period["quarter"]

        # Always-present financial dims
        row["account"] = rng.choice(ACCOUNTS)
        row["profit_center"] = rng.choice(PROFIT_CENTERS)
        row["cost_center"] = rng.choice(COST_CENTERS)
        row["version"] = rng.choice(VERSIONS)
        row["currency"] = currency

        # Use-case specific fields
        if any(k in uc for k in ("p&l", "revenue", "budget", "forecast", "opex", "cost", "financial")):
            row["amount"] = maybe_null(round(rng.uniform(-500_000, 2_000_000), 2), null_rate, rng)
            row["ytd_amount"] = maybe_null(round(rng.uniform(-1_000_000, 5_000_000), 2), null_rate, rng)
            row["prior_year_amount"] = maybe_null(round(rng.uniform(-500_000, 2_000_000), 2), null_rate, rng)
            row["variance"] = maybe_null(round(rng.uniform(-200_000, 200_000), 2), null_rate, rng)
            row["variance_pct"] = maybe_null(round(rng.uniform(-50, 50), 1), null_rate, rng)
            row["notes"] = maybe_null(rng.choice(["On track", "Over budget", "Under review", "Approved", "Pending"]), null_rate, rng)

        elif any(k in uc for k in ("sales", "saas", "retail")):
            products = ["Pro Plan", "Enterprise Plan", "Starter Plan", "Add-on: Storage", "Add-on: Support", "Hardware Bundle", "Consulting"]
            regions = ["Northeast", "Southeast", "Midwest", "West", "International"]
            row["product"] = maybe_null(rng.choice(products), null_rate, rng)
            row["region"] = maybe_null(rng.choice(regions), null_rate, rng)
            row["revenue"] = maybe_null(round(rng.uniform(0, 500_000), 2), null_rate, rng)
            row["units_sold"] = maybe_null(rng.randint(0, 5000), null_rate, rng)
            row["avg_deal_size"] = maybe_null(round(rng.uniform(500, 50_000), 2), null_rate, rng)
            row["new_customers"] = maybe_null(rng.randint(0, 200), null_rate, rng)
            row["churn_pct"] = maybe_null(round(rng.uniform(0, 10), 2), null_rate, rng)
            row["quota"] = maybe_null(round(rng.uniform(100_000, 600_000), 2), null_rate, rng)
            row["attainment_pct"] = maybe_null(round(rng.uniform(50, 140), 1), null_rate, rng)

        elif any(k in uc for k in ("headcount", "hr", "people", "employee")):
            depts = ["Engineering", "Product", "Design", "Sales", "Marketing", "Finance", "Legal", "Operations"]
            levels = ["IC1", "IC2", "IC3", "IC4", "M1", "M2", "Director", "VP", "C-Level"]
            row["department"] = maybe_null(rng.choice(depts), null_rate, rng)
            row["level"] = maybe_null(rng.choice(levels), null_rate, rng)
            row["headcount"] = maybe_null(rng.randint(1, 300), null_rate, rng)
            row["hires"] = maybe_null(rng.randint(0, 30), null_rate, rng)
            row["attrition"] = maybe_null(rng.randint(0, 15), null_rate, rng)
            row["open_reqs"] = maybe_null(rng.randint(0, 50), null_rate, rng)
            row["avg_salary"] = maybe_null(round(rng.uniform(60_000, 350_000), 0), null_rate, rng)
            row["total_comp_cost"] = maybe_null(round(rng.uniform(500_000, 20_000_000), 2), null_rate, rng)

        elif "project" in uc:
            projects = ["Platform Migration", "New Product Launch", "Market Expansion",
                        "Compliance Initiative", "Digital Transformation", "Cost Reduction Program"]
            statuses = ["On Track", "At Risk", "Behind Schedule", "Completed", "On Hold"]
            row["project_name"] = maybe_null(rng.choice(projects), null_rate, rng)
            row["project_id"] = f"PRJ-{rng.randint(1000, 9999)}"
            row["status"] = maybe_null(rng.choice(statuses), null_rate, rng)
            row["budget"] = maybe_null(round(rng.uniform(50_000, 5_000_000), 2), null_rate, rng)
            row["actuals"] = maybe_null(round(rng.uniform(0, 5_000_000), 2), null_rate, rng)
            row["remaining_budget"] = maybe_null(round(rng.uniform(0, 3_000_000), 2), null_rate, rng)
            row["completion_pct"] = maybe_null(round(rng.uniform(0, 100), 1), null_rate, rng)
            row["milestones_hit"] = maybe_null(rng.randint(0, 12), null_rate, rng)

        else:
            row["amount"] = maybe_null(round(rng.uniform(-200_000, 1_000_000), 2), null_rate, rng)
            row["budget_amount"] = maybe_null(round(rng.uniform(0, 1_000_000), 2), null_rate, rng)
            row["variance"] = maybe_null(round(rng.uniform(-100_000, 100_000), 2), null_rate, rng)
            row["category"] = maybe_null(rng.choice(["Revenue", "COGS", "OpEx", "CapEx", "Headcount", "Other"]), null_rate, rng)
            row["sub_category"] = maybe_null(rng.choice(["Direct", "Indirect", "Allocated", "Unallocated"]), null_rate, rng)
            row["status"] = maybe_null(rng.choice(["Actual", "Estimated", "Preliminary", "Final"]), null_rate, rng)

        result.append(row)

    return result


def rows_to_csv(rows: list[dict]) -> str:
    if not rows:
        return ""
    buf = io.StringIO()
    writer = csv.DictWriter(buf, fieldnames=list(rows[0].keys()))
    writer.writeheader()
    writer.writerows(rows)
    return buf.getvalue()


def rows_to_md_table(rows: list[dict], max_rows: int = 20) -> str:
    if not rows:
        return ""
    headers = list(rows[0].keys())
    lines = ["| " + " | ".join(headers) + " |"]
    lines.append("| " + " | ".join(["---"] * len(headers)) + " |")
    for row in rows[:max_rows]:
        lines.append("| " + " | ".join(str(row.get(h, "")) for h in headers) + " |")
    if len(rows) > max_rows:
        lines.append(f"\n_... and {len(rows) - max_rows} more rows (use format='json' or 'csv' for full output)_")
    return "\n".join(lines)


# ── MCP Tool ───────────────────────────────────────────────────────────────────

@mcp.tool
def generate_sample_data(
    use_case: str,
    rows: int = 100,
    format: Literal["json", "csv", "table"] = "csv",
    locale: Literal["en-US", "en-GB", "fr-FR", "de-DE", "ja-JP", "es-ES"] = "en-US",
    null_rate: float = 0.0,
    seed: Optional[int] = None,
    include_id: bool = True,
) -> str:
    """
    Generate realistic sample data for any use case.

    Every dataset includes mandatory dimensions on every row:
      - account (chart-of-accounts: 4xxx Revenue → 9xxx Net Income)
      - profit_center (8 regional/segment options)
      - cost_center (15 functional options)
      - version (Actual / Budget / Forecast / Revised Forecast / Prior Year)

    Every row also has a monthly date stamp drawn from a fixed 3-year spine
    (current year minus 2 through current year, 36 periods total):
      - fiscal_year, period (YYYY-MM), period_label (Mon YYYY), quarter

    Use cases with tailored extra fields:
      - P&L / budget / forecast / opex / cost / financial → amount, ytd_amount, variance, variance_pct
      - Sales / SaaS / retail → product, region, revenue, units_sold, quota, attainment_pct
      - Headcount / HR / employee → department, level, headcount, hires, attrition, avg_salary
      - Project → project_name, status, budget, actuals, completion_pct
      - Anything else → generic amount, budget_amount, variance, category

    Args:
        use_case: Describe the dataset (e.g. "P&L reporting", "Sales performance", "Headcount planning")
        rows: Number of rows to generate (1–5000, default 100)
        format: Output format — "json", "csv", or "table" (markdown preview, max 20 rows shown)
        locale: Locale for currency (en-US=USD, en-GB=GBP, fr-FR/de-DE/es-ES=EUR, ja-JP=JPY)
        null_rate: Percentage of non-mandatory fields to set to null (0–50)
        seed: Integer seed for reproducible output (omit for random)
        include_id: Whether to include an auto-increment id column (default true)

    Returns:
        The generated dataset as JSON string, CSV string, or a markdown table preview.
    """
    rows = max(1, min(rows, 5000))
    null_rate = max(0.0, min(50.0, null_rate))
    if seed is None:
        seed = random.randint(0, 999_999)

    data = generate_rows(
        use_case=use_case,
        rows=rows,
        locale=locale,
        null_rate=null_rate,
        seed=seed,
        include_id=include_id,
    )

    current_year = date.today().year
    meta = (
        f"# DataForge — {use_case}\n"
        f"Rows: {len(data)} | Format: {format} | Locale: {locale} | "
        f"Date spine: {current_year-2}–{current_year} (36 monthly periods) | "
        f"Seed: {seed} | Null rate: {null_rate}%\n"
        f"Always-present dims: account · profit_center · cost_center · version\n\n"
    )

    if format == "json":
        return meta + json.dumps(data, indent=2)
    elif format == "csv":
        return meta + rows_to_csv(data)
    else:
        return meta + rows_to_md_table(data)


if __name__ == "__main__":
    mcp.run(transport="http", port=8000)
