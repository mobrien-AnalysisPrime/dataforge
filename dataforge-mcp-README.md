# DataForge MCP Server

A remote MCP server that exposes the **DataForge** sample data generator as a tool directly inside Claude.ai and any Anthropic API client.

Every generated dataset always includes:
- ★ `account` · `profit_center` · `cost_center` · `version` (mandatory financial dimensions)  
- ⏱ `fiscal_year` · `period` · `period_label` · `quarter` (3-year monthly spine, 36 periods)

---

## Quick Start (Local)

```bash
pip install -r requirements.txt
python server.py
# Server running at http://localhost:8000/mcp
```

---

## Deploy to Render (Recommended — Free Tier Available)

1. Push this folder to a GitHub repo
2. Go to [render.com](https://render.com) → **New Web Service**
3. Connect your repo — Render auto-detects `render.yaml`
4. Deploy → your server URL will be `https://dataforge-mcp.onrender.com`

---

## Deploy to Railway

```bash
npm install -g @railway/cli
railway login
railway init
railway up
```

---

## Deploy to Google Cloud Run

```bash
# Build and push
gcloud builds submit --tag gcr.io/YOUR_PROJECT/dataforge-mcp

# Deploy
gcloud run deploy dataforge-mcp \
  --image gcr.io/YOUR_PROJECT/dataforge-mcp \
  --platform managed \
  --allow-unauthenticated \
  --port 8000
```

---

## Add to Claude.ai as a Custom Connector

Once deployed, add your server to Claude.ai:

1. Go to **claude.ai → Settings → Connectors**
2. Click **"Add custom connector"**
3. Enter your server URL: `https://your-deployed-url.com/mcp`
4. Click **"Add"**
5. The `generate_sample_data` tool will now appear in Claude's tool panel ✓

> **Requires:** Claude Pro, Max, Teams, or Enterprise plan

---

## Use via Anthropic API

```python
import anthropic

client = anthropic.Anthropic()

response = client.beta.messages.create(
    model="claude-sonnet-4-20250514",
    max_tokens=1000,
    messages=[{
        "role": "user",
        "content": "Generate 500 rows of P&L reporting data as CSV"
    }],
    mcp_servers=[{
        "type": "url",
        "url": "https://your-deployed-url.com/mcp",
        "name": "dataforge"
    }],
    extra_headers={"anthropic-beta": "mcp-client-2025-04-04"}
)

print(response.content)
```

---

## Tool Reference: `generate_sample_data`

| Parameter | Type | Default | Description |
|-----------|------|---------|-------------|
| `use_case` | string | required | Describe the dataset (e.g. "P&L reporting", "Headcount planning") |
| `rows` | int | 100 | Number of rows (1–5000) |
| `format` | string | "csv" | Output format: `json`, `csv`, or `table` |
| `locale` | string | "en-US" | Locale for currency (en-US, en-GB, fr-FR, de-DE, ja-JP, es-ES) |
| `null_rate` | float | 0.0 | % of non-mandatory fields to null out (0–50) |
| `seed` | int | random | Seed for reproducible output |
| `include_id` | bool | true | Include auto-increment id column |

### Use Cases & Extra Fields

| Keywords in use_case | Extra fields generated |
|---------------------|----------------------|
| p&l, budget, forecast, opex, cost, financial | amount, ytd_amount, prior_year_amount, variance, variance_pct, notes |
| sales, saas, retail | product, region, revenue, units_sold, avg_deal_size, new_customers, churn_pct, quota, attainment_pct |
| headcount, hr, employee, people | department, level, headcount, hires, attrition, open_reqs, avg_salary, total_comp_cost |
| project | project_name, project_id, status, budget, actuals, remaining_budget, completion_pct, milestones_hit |
| anything else | amount, budget_amount, variance, category, sub_category, status |

---

## Always-Present Fields (Every Row)

**Time dimensions** (3-year monthly spine):
- `fiscal_year` — e.g. `2024`
- `period` — e.g. `2024-03`
- `period_label` — e.g. `Mar 2024`
- `quarter` — e.g. `Q1 2024`

**Financial dimensions:**
- `account` — Chart-of-accounts codes: 4xxx Revenue → 9xxx Net Income (18 options)
- `profit_center` — 8 regional/segment PCs (PC-100 North America … PC-800 Government)
- `cost_center` — 15 functional CCs (Engineering, Sales, Finance, IT, Operations, etc.)
- `version` — Actual / Budget / Forecast / Revised Forecast / Prior Year
- `currency` — Based on locale

---

## Sharing

The Claude.ai artifact version of DataForge can be shared directly:  
Open the artifact → click **Share** (↗ icon) → copy the public link.

No Claude account is required to view or use a shared artifact.
