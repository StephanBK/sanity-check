import json
import os
import statistics
from datetime import date, datetime
from typing import Optional

from fastapi import FastAPI, File, UploadFile, HTTPException
from fastapi.responses import HTMLResponse, JSONResponse
from fastapi.staticfiles import StaticFiles
import openpyxl
from openpyxl import load_workbook

app = FastAPI(title="INOVUES Sanity Check")

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
BASELINE_ESTIMATES_PATH = os.path.join(BASE_DIR, "baseline_estimates.json")
BASELINE_STATS_PATH = os.path.join(BASE_DIR, "baseline_stats.json")
CHECKS_HISTORY_PATH = os.path.join(BASE_DIR, "checks_history.json")

METRICS = [
    "gross_profit_margin",              # PRIMARY check
    "avg_panel_area_ft2",
    "sell_price_per_sf",
    "sell_price_per_panel",
    "igr_desired_margin_product",
    "igr_desired_margin_install",
    "swr_desired_margin_product",
    "swr_desired_margin_install",
    "total_cost_per_sf",
    "total_cost_per_panel",
    "materials_pct_of_product_cost",
    "shipping_cost_per_panel",
    "shipping_margin",
    "glazing_ship_pct",                 # NEW: L65, hard threshold >10% YELLOW / >12% RED
    "shipping_pct_of_total_cost",       # NEW: N5 / total project cost, ±20% band
]

# Metrics that are the headline checks (displayed prominently)
PRIMARY_METRICS = {"gross_profit_margin"}

METRIC_LABELS = {
    "gross_profit_margin":            "Gross Profit Margin (%) ★",
    "avg_panel_area_ft2":             "Avg Panel Area (ft²/panel)",
    "sell_price_per_sf":              "Sell Price per SF ($/SF)",
    "sell_price_per_panel":           "Sell Price per Panel ($/panel)",
    "igr_desired_margin_product":     "IGR Desired Margin – Product (%)",
    "igr_desired_margin_install":     "IGR Desired Margin – Install (%)",
    "swr_desired_margin_product":     "SWR Desired Margin – Product (%)",
    "swr_desired_margin_install":     "SWR Desired Margin – Install (%)",
    "total_cost_per_sf":              "Total Cost per SF ($/SF)",
    "total_cost_per_panel":           "Total Cost per Panel ($/panel)",
    "materials_pct_of_product_cost":  "Materials as % of Product Cost",
    "shipping_cost_per_panel":        "Shipping Cost per Panel ($/panel)",
    "shipping_margin":                "Shipping Margin (%)",
    "glazing_ship_pct":               "Glazing Ship% (L65)",
    "shipping_pct_of_total_cost":     "Shipping as % of Total Project Cost",
}

IS_PERCENT = {
    "gross_profit_margin",
    "igr_desired_margin_product", "igr_desired_margin_install",
    "swr_desired_margin_product", "swr_desired_margin_install",
    "materials_pct_of_product_cost", "shipping_margin",
    "glazing_ship_pct", "shipping_pct_of_total_cost",
}

# Hard-threshold metrics: override baseline ±20% band with explicit cutoffs.
# {yellow_above: X, red_above: Y}  means value > X → YELLOW, value > Y → RED.
HARD_THRESHOLDS = {
    "glazing_ship_pct": {"yellow_above": 0.10, "red_above": 0.12},
}


def load_json(path):
    if not os.path.exists(path):
        return []
    with open(path) as f:
        return json.load(f)


def save_json(path, data):
    with open(path, "w") as f:
        json.dump(data, f, indent=2)


def extract_metrics(ws, fname):
    row = {"filename": fname}

    fixed = {
        "B1": "project_name", "B3": "estimate_date", "B5": "reviewed_by",
        "I2": "igr_panel_count", "I10": "swr_panel_count",
        "I11": "swr_total_area_ft2", "J11": "avg_panel_area_ft2",
        "N9": "sell_price_per_sf", "N10": "sell_price_per_panel",
        "P4": "gross_profit_margin", "P10": "net_profit_margin",
        "S2": "igr_desired_margin_product", "W2": "igr_desired_margin_install",
        "S10": "swr_desired_margin_product", "W10": "swr_desired_margin_install",
        "N5": "packaging_shipping_total",
    }
    for cell, key in fixed.items():
        val = ws[cell].value
        if isinstance(val, (date, datetime)):
            val = str(val)
        row[key] = val

    # Anchor: Total Project Costs
    row["total_cost_per_panel"] = None
    row["total_cost_per_sf"] = None
    for r in range(160, 220):
        if ws.cell(row=r, column=13).value and "Total Project Costs" in str(ws.cell(row=r, column=13).value):
            row["total_cost_per_panel"] = ws.cell(row=r, column=15).value
            row["total_cost_per_sf"] = ws.cell(row=r, column=16).value
            break

    # Anchor: SWR Materials
    row["materials_pct_of_product_cost"] = None
    for r in range(60, 120):
        if ws.cell(row=r, column=13).value and "SWR Materials" in str(ws.cell(row=r, column=13).value):
            row["materials_pct_of_product_cost"] = ws.cell(row=r, column=18).value
            break

    # Anchor: Shipping With Margin
    row["shipping_margin"] = None
    row["shipping_cost_per_panel"] = None
    for r in range(100, 180):
        k = ws.cell(row=r, column=11).value
        m = ws.cell(row=r, column=13).value
        if k and str(k).strip() == "With Margin" and m and "Shipping" in str(m):
            row["shipping_margin"] = ws.cell(row=r, column=12).value
            row["shipping_cost_per_panel"] = ws.cell(row=r, column=15).value
            break

    # NEW: Glazing Ship% (L65). Only include if numeric (skip #DIV/0! strings).
    l65 = ws["L65"].value
    row["glazing_ship_pct"] = l65 if isinstance(l65, (int, float)) else None

    # NEW: Shipping as % of total project cost = N5 / (total_cost_per_panel × swr_panel_count)
    row["shipping_pct_of_total_cost"] = None
    try:
        pkg_ship = row.get("packaging_shipping_total")
        tc_panel = row.get("total_cost_per_panel")
        swr_n = row.get("swr_panel_count")
        if (isinstance(pkg_ship, (int, float)) and isinstance(tc_panel, (int, float))
                and isinstance(swr_n, (int, float)) and tc_panel * swr_n > 0):
            row["shipping_pct_of_total_cost"] = pkg_ship / (tc_panel * swr_n)
    except Exception:
        pass

    return row


def compute_stats(estimates):
    stats = {}
    for metric in METRICS:
        values = [
            r[metric] for r in estimates
            if r.get(metric) is not None and r[metric] != 0
        ]
        if not values:
            continue
        mean = statistics.mean(values)
        stats[metric] = {
            "n": len(values),
            "min": min(values),
            "max": max(values),
            "mean": mean,
            "mean_minus_20pct": mean * 0.8,
            "mean_plus_20pct": mean * 1.2,
        }
    return stats


def flag_metric(metric, value, stat):
    """Return status (GREEN/YELLOW/RED/MISSING) for a metric value.

    Hard-threshold metrics (in HARD_THRESHOLDS) ignore baseline stats and use
    explicit cutoffs. Everything else uses min/max + ±20% band from baseline.
    """
    if value is None:
        return "MISSING"

    if metric in HARD_THRESHOLDS:
        t = HARD_THRESHOLDS[metric]
        if value > t["red_above"]:
            return "RED"
        if value > t["yellow_above"]:
            return "YELLOW"
        return "GREEN"

    mn = stat["min"]
    mx = stat["max"]
    lo = stat["mean_minus_20pct"]
    hi = stat["mean_plus_20pct"]
    if value < mn or value > mx:
        return "RED"
    if value < lo or value > hi:
        return "YELLOW"
    return "GREEN"


def run_sanity_check(extracted, stats):
    flags = {}
    for metric in METRICS:
        value = extracted.get(metric)

        # Hard-threshold metrics don't need baseline stats
        if metric in HARD_THRESHOLDS:
            status = flag_metric(metric, value, None)
            flags[metric] = {
                "status": status,
                "value": value,
                "direction": "HIGH" if (status in ("RED", "YELLOW") and value is not None) else None,
                "threshold_yellow": HARD_THRESHOLDS[metric]["yellow_above"],
                "threshold_red": HARD_THRESHOLDS[metric]["red_above"],
                "is_primary": metric in PRIMARY_METRICS,
                "rule": "hard_threshold",
            }
            continue

        if metric not in stats:
            flags[metric] = {
                "status": "NO_BASELINE",
                "value": value,
                "is_primary": metric in PRIMARY_METRICS,
                "rule": "baseline_band",
            }
            continue

        stat = stats[metric]
        status = flag_metric(metric, value, stat)
        direction = None
        if status in ("RED", "YELLOW") and value is not None:
            direction = "HIGH" if value > stat["mean"] else "LOW"
        flags[metric] = {
            "status": status,
            "value": value,
            "direction": direction,
            "mean": stat["mean"],
            "min": stat["min"],
            "max": stat["max"],
            "mean_minus_20pct": stat["mean_minus_20pct"],
            "mean_plus_20pct": stat["mean_plus_20pct"],
            "is_primary": metric in PRIMARY_METRICS,
            "rule": "baseline_band",
        }
    return flags


# ── Routes ────────────────────────────────────────────────────────────────────

@app.get("/", response_class=HTMLResponse)
def index():
    with open(os.path.join(BASE_DIR, "static", "index.html")) as f:
        return f.read()


@app.get("/api/health")
def health():
    estimates = load_json(BASELINE_ESTIMATES_PATH)
    return {"status": "ok", "baseline_count": len(estimates)}


@app.get("/api/baseline/stats")
def get_baseline_stats():
    return load_json(BASELINE_STATS_PATH)


@app.post("/api/check")
async def check_estimate(file: UploadFile = File(...)):
    if not file.filename.endswith(".xlsx"):
        raise HTTPException(status_code=400, detail="Only .xlsx files are supported.")

    contents = await file.read()
    import io
    wb = load_workbook(io.BytesIO(contents), data_only=True)

    if "EST-1" not in wb.sheetnames:
        raise HTTPException(status_code=400, detail="No EST-1 tab found in this file.")

    ws = wb["EST-1"]
    extracted = extract_metrics(ws, file.filename)

    stats = load_json(BASELINE_STATS_PATH)
    if isinstance(stats, list):
        stats = stats[0] if stats else {}

    flags = run_sanity_check(extracted, stats)

    # Save to history
    history = load_json(CHECKS_HISTORY_PATH)
    history.append({
        "filename": file.filename,
        "checked_at": datetime.utcnow().isoformat(),
        "project_name": extracted.get("project_name"),
        "extracted": extracted,
        "flags": flags,
    })
    save_json(CHECKS_HISTORY_PATH, history)

    return {
        "filename": file.filename,
        "project_name": extracted.get("project_name"),
        "swr_panel_count": extracted.get("swr_panel_count"),
        "igr_panel_count": extracted.get("igr_panel_count"),
        "flags": flags,
        "metric_labels": METRIC_LABELS,
        "is_percent": list(IS_PERCENT),
        "primary_metrics": list(PRIMARY_METRICS),
    }


@app.post("/api/baseline/add")
async def add_to_baseline(file: UploadFile = File(...)):
    """Add a newly reviewed estimate to the baseline and recompute stats."""
    if not file.filename.endswith(".xlsx"):
        raise HTTPException(status_code=400, detail="Only .xlsx files are supported.")

    contents = await file.read()
    import io
    wb = load_workbook(io.BytesIO(contents), data_only=True)

    if "EST-1" not in wb.sheetnames:
        raise HTTPException(status_code=400, detail="No EST-1 tab found in this file.")

    ws = wb["EST-1"]
    extracted = extract_metrics(ws, file.filename)

    estimates = load_json(BASELINE_ESTIMATES_PATH)
    # Avoid duplicates by filename
    existing = [e["filename"] for e in estimates]
    if file.filename in existing:
        raise HTTPException(status_code=409, detail=f"{file.filename} is already in the baseline.")

    estimates.append(extracted)
    save_json(BASELINE_ESTIMATES_PATH, estimates)

    new_stats = compute_stats(estimates)
    save_json(BASELINE_STATS_PATH, new_stats)

    return {
        "message": f"Added {file.filename} to baseline.",
        "baseline_count": len(estimates),
        "new_stats": new_stats,
    }


@app.get("/api/history")
def get_history():
    return load_json(CHECKS_HISTORY_PATH)


app.mount("/static", StaticFiles(directory=os.path.join(BASE_DIR, "static")), name="static")
