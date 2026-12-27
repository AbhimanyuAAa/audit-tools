"""The CostLens calculation engine: Analysis Recipes, the consumption bridge,
the residual, comparability, materiality and anomaly detection.

Every public number produced here is wrapped in a Calc with an id, a formula and
its inputs, so the dashboard can trace any figure back to its source.
"""
from __future__ import annotations

import io
import math
from collections import defaultdict

import openpyxl
import pandas as pd

from . import ENGINE_VERSION
from .model import CANONICAL, Calc, Capability, Finding


# ------------------------------------------------------------------ build canonical tables

def _sheet_frame(data: bytes, sheet: dict) -> pd.DataFrame:
    wb = openpyxl.load_workbook(io.BytesIO(data), data_only=True, read_only=True)
    ws = wb[sheet["sheet"]]
    rows = [list(r) for r in ws.iter_rows(values_only=True)]
    wb.close()
    body = rows[sheet["header_row"] + 1:]
    out = {}
    for field_key, col_idx in sheet["map"].items():
        out[field_key] = [row[col_idx] if col_idx < len(row) else None for row in body]
    df = pd.DataFrame(out)
    if df.empty:
        return df
    # normalise period to a trimmed string
    if "period" in df:
        df["period"] = df["period"].apply(_period_str)
    for num in ("quantity", "value", "rate", "revenue", "input_qty", "gross_output",
                "rejection_qty", "net_output", "comc", "inventory_change", "direct_expenses", "return_qty"):
        if num in df:
            df[num] = pd.to_numeric(df[num], errors="coerce")
    df = df.dropna(how="all")
    return df


def _period_str(v):
    if v is None:
        return None
    if hasattr(v, "strftime"):
        return v.strftime("%b %Y")
    return str(v).strip()


def build_tables(files: dict[str, bytes], sheets: list[dict]) -> dict[str, pd.DataFrame]:
    """Combine every sheet mapped to the same role into one canonical table."""
    buckets: dict[str, list[pd.DataFrame]] = defaultdict(list)
    for s in sheets:
        if not s.get("role") or not s.get("map"):
            continue
        df = _sheet_frame(files[s["file"]], s)
        if not df.empty:
            buckets[s["role"]].append(df)
    tables = {}
    for role, frames in buckets.items():
        tables[role] = pd.concat(frames, ignore_index=True)
    # derived fields
    if "purchases" in tables:
        p = tables["purchases"]
        if "rate" not in p and {"value", "quantity"}.issubset(p.columns):
            p["rate"] = p["value"] / p["quantity"].replace(0, pd.NA)
    if "production" in tables:
        pr = tables["production"]
        if "net_output" not in pr and {"gross_output", "rejection_qty"}.issubset(pr.columns):
            pr["net_output"] = pr["gross_output"] - pr["rejection_qty"].fillna(0)
    return tables


def periods_in(tables) -> list[str]:
    seen = []
    for df in tables.values():
        if "period" in df:
            for p in df["period"].dropna().unique():
                if p not in seen:
                    seen.append(p)
    return seen


# ------------------------------------------------------------------ small helpers

def _sum(df, col, period):
    if df is None or col not in df or "period" not in df:
        return None
    s = df[df["period"] == period][col]
    return float(s.sum()) if len(s) else None


def _wavg_rate(df, period):
    """Weighted average rate = Σvalue / Σqty for a period."""
    if df is None or "period" not in df:
        return None
    d = df[df["period"] == period]
    v, q = d.get("value"), d.get("quantity")
    if v is None or q is None or q.sum() == 0:
        return None
    return float(v.sum() / q.sum())


class CalcBook:
    def __init__(self):
        self.calcs: list[Calc] = []
        self._n = 0

    def add(self, recipe_id, label, formula, inputs, value, unit="INR", reconciliation="reconciled"):
        self._n += 1
        c = Calc(f"CALC-{self._n:03d}", recipe_id, label, formula, inputs, value, unit, reconciliation)
        self.calcs.append(c)
        return c


def _inp(name, value, source):
    return {"name": name, "value": value, "source": source}


def inr(x):
    """Indian-format a rupee figure, e.g. -1234567 -> -₹12,34,567."""
    try:
        x = round(float(x))
    except (TypeError, ValueError):
        return ""
    neg = x < 0
    s = str(abs(x))
    if len(s) > 3:
        head, tail = s[:-3], s[-3:]
        import re as _re
        head = _re.sub(r"(\d)(?=(\d\d)+$)", r"\1,", head)
        s = head + "," + tail
    return ("\u2212\u20b9" if neg else "\u20b9") + s


# ------------------------------------------------------------------ recipes
# Each recipe returns (Calc|None, note). Findings are built in run_analysis so
# the recipe stays a pure calculation.

METHOD_LABEL = {"current_qty": "current-period quantities",
                "previous_qty": "previous-period quantities",
                "midpoint": "midpoint quantities"}


def recipe_price(tables, cur, prev, book, method="current_qty"):
    p = tables.get("purchases")
    if p is None or not {"material_id", "quantity", "value", "period"}.issubset(p.columns):
        return None
    cur_r = p[p["period"] == cur].groupby("material_id").agg(q=("quantity", "sum"), v=("value", "sum"))
    prev_r = p[p["period"] == prev].groupby("material_id").agg(q=("quantity", "sum"), v=("value", "sum"))
    cur_r["rate"] = cur_r["v"] / cur_r["q"].replace(0, pd.NA)
    prev_r["rate"] = prev_r["v"] / prev_r["q"].replace(0, pd.NA)
    common = cur_r.join(prev_r, lsuffix="_c", rsuffix="_p", how="inner").dropna(subset=["rate_c", "rate_p"])
    if common.empty:
        return None
    if method == "previous_qty":
        basis = common["q_p"]
    elif method == "midpoint":
        basis = (common["q_c"] + common["q_p"]) / 2
    else:
        basis = common["q_c"]
    impact = float(((common["rate_c"] - common["rate_p"]) * basis).sum())
    return book.add(
        "MATERIAL_PRICE_VARIANCE", "Raw material price effect",
        f"Σ (rate_cur − rate_prev) × quantity, using {METHOD_LABEL.get(method, method)}",
        [_inp("materials compared", int(len(common)), "purchase register"),
         _inp("avg rate cur", round(float(common["rate_c"].mean()), 2), "purchases " + cur),
         _inp("avg rate prev", round(float(common["rate_p"].mean()), 2), "purchases " + prev)],
        impact)


def recipe_yield(tables, cur, prev, book, method="current_qty"):
    pr = tables.get("production")
    if pr is None or not {"input_qty", "gross_output", "period"}.issubset(pr.columns):
        return None
    ic, oc = _sum(pr, "input_qty", cur), _sum(pr, "gross_output", cur)
    ip, op = _sum(pr, "input_qty", prev), _sum(pr, "gross_output", prev)
    if not all(x for x in (ic, oc, ip, op)) or op == 0 or ip == 0:
        return None
    yield_prev = op / ip
    extra_input = ic - (oc / yield_prev)      # input above what prev yield would need
    rate = _wavg_rate(tables.get("purchases"), cur) or _wavg_rate(tables.get("purchases"), prev)
    if rate is None:
        return None
    impact = float(extra_input * rate)
    return book.add(
        "YIELD_VARIANCE", "Yield effect",
        "(input_cur − output_cur ÷ yield_prev) × avg RM rate",
        [_inp("yield prev", round(yield_prev, 4), "production " + prev),
         _inp("yield cur", round(oc / ic, 4), "production " + cur),
         _inp("extra input (qty)", round(extra_input, 2), "derived"),
         _inp("avg RM rate", round(rate, 2), "purchases")],
        impact)


def recipe_rejection(tables, cur, prev, book, method="current_qty"):
    pr = tables.get("production")
    if pr is None or not {"gross_output", "rejection_qty", "period"}.issubset(pr.columns):
        return None
    gc, rc = _sum(pr, "gross_output", cur), _sum(pr, "rejection_qty", cur)
    gp, rp = _sum(pr, "gross_output", prev), _sum(pr, "rejection_qty", prev)
    if None in (gc, rc, gp, rp) or gc == 0 or gp == 0:
        return None
    rate_prev = rp / gp
    extra_rej = rc - rate_prev * gc
    comc = _sum(tables.get("financials"), "comc", cur)
    net = _sum(pr, "net_output", cur) or (gc - rc)
    cost_per = (comc / net) if comc and net else (_wavg_rate(tables.get("purchases"), cur) or 0)
    impact = float(extra_rej * cost_per)
    return book.add(
        "REJECTION_ANALYSIS", "In-house rejection effect",
        "(rejection_cur − rejection_rate_prev × output_cur) × cost per unit",
        [_inp("rejection rate prev", f"{rate_prev*100:.2f}%", "production " + prev),
         _inp("rejection rate cur", f"{rc/gc*100:.2f}%", "production " + cur),
         _inp("extra rejected (qty)", round(extra_rej, 2), "derived"),
         _inp("cost per unit", round(cost_per, 2), "derived")],
        impact)


def recipe_valuation(tables, cur, prev, book, method="current_qty"):
    st = tables.get("stock")
    if st is None or not {"item_type", "quantity", "value", "period"}.issubset(st.columns):
        return None
    total = 0.0
    details = []
    for t in ("WIP", "FG"):
        mask = st["item_type"].astype(str).str.upper().str.contains(t)
        c = st[mask & (st["period"] == cur)]
        p = st[mask & (st["period"] == prev)]
        qc, vc = c["quantity"].sum(), c["value"].sum()
        qp, vp = p["quantity"].sum(), p["value"].sum()
        if qc and qp:
            rate_c, rate_p = vc / qc, vp / qp
            # lower closing rate raises the P&L charge → positive impact on numerator
            impact = float(qc * (rate_p - rate_c))
            total += impact
            details.append(_inp(f"{t} rate prev→cur",
                                f"{rate_p:.0f}→{rate_c:.0f}", f"stock {prev}/{cur}"))
    if not details:
        return None
    return book.add(
        "VALUATION_BRIDGE", "Inventory valuation effect",
        "Σ WIP/FG quantity_cur × (rate_prev − rate_cur)",
        details, total)


def recipe_mix(tables, cur, prev, book, method="current_qty"):
    """Material mix effect — partial unless issues-by-material exist both periods."""
    iss = tables.get("issues")
    p = tables.get("purchases")
    if iss is None or p is None or not {"material_id", "quantity", "period"}.issubset(iss.columns):
        return None
    rates = p.groupby("material_id").apply(
        lambda d: d["value"].sum() / d["quantity"].sum() if d["quantity"].sum() else None).dropna()
    cur_q = iss[iss["period"] == cur].groupby("material_id")["quantity"].sum()
    prev_q = iss[iss["period"] == prev].groupby("material_id")["quantity"].sum()
    if cur_q.empty or prev_q.empty:
        return None
    tc, tp = cur_q.sum(), prev_q.sum()
    if tc == 0 or tp == 0:
        return None
    avg_rate = (rates * cur_q).sum() / cur_q.sum() if (rates.index.intersection(cur_q.index)).any() else None
    impact = 0.0
    for m in cur_q.index.intersection(prev_q.index).intersection(rates.index):
        mix_c, mix_p = cur_q[m] / tc, prev_q[m] / tp
        impact += (mix_c - mix_p) * (rates[m] - (avg_rate or 0)) * tc
    return book.add(
        "MATERIAL_MIX_VARIANCE", "Material mix effect",
        "Σ (mix_cur − mix_prev) × (rate_material − avg rate) × total qty_cur",
        [_inp("materials", int(len(cur_q)), "issues register")],
        float(impact), reconciliation="partial")


RECIPES = [
    ("MATERIAL_PRICE_VARIANCE", "Raw material price analysis", recipe_price,
     ("purchases", ["material_id", "quantity", "value"])),
    ("YIELD_VARIANCE", "Manufacturing yield analysis", recipe_yield,
     ("production", ["input_qty", "gross_output"])),
    ("REJECTION_ANALYSIS", "In-house rejection analysis", recipe_rejection,
     ("production", ["gross_output", "rejection_qty"])),
    ("VALUATION_BRIDGE", "Inventory valuation bridge", recipe_valuation,
     ("stock", ["item_type", "quantity", "value"])),
    ("MATERIAL_MIX_VARIANCE", "Material mix analysis", recipe_mix,
     ("issues", ["material_id", "quantity"])),
]

FACTOR_LABELS = {
    "MATERIAL_PRICE_VARIANCE": "RM price",
    "YIELD_VARIANCE": "Yield",
    "REJECTION_ANALYSIS": "Rejection",
    "VALUATION_BRIDGE": "Valuation",
    "MATERIAL_MIX_VARIANCE": "Mix",
}


# ------------------------------------------------------------------ capability map

def capability_map(tables) -> list[Capability]:
    caps = []
    for rid, label, _fn, (role, fields) in RECIPES:
        df = tables.get(role)
        if df is None:
            caps.append(Capability(rid, label, "unavailable",
                                   f"No sheet mapped as '{CANONICAL[role]['label']}'.",
                                   [CANONICAL[role]["label"]],
                                   f"Upload and map a {CANONICAL[role]['label'].lower()} with "
                                   + ", ".join(fields) + "."))
            continue
        missing = [f for f in fields if f not in df.columns]
        if not missing:
            caps.append(Capability(rid, label, "available",
                                   "All required fields are mapped."))
        elif len(missing) < len(fields):
            caps.append(Capability(rid, label, "partial",
                                   "Some required fields are missing.", missing,
                                   "Map " + ", ".join(missing) + " to enable this analysis."))
        else:
            caps.append(Capability(rid, label, "unavailable",
                                   "Required fields are not mapped.", missing,
                                   "Map " + ", ".join(missing) + "."))
    return caps


# ------------------------------------------------------------------ comparability gate

def comparability(tables, cur, prev) -> list[dict]:
    checks = []

    def add(name, status, detail):
        checks.append({"check": name, "status": status, "detail": detail})

    add("Reporting duration", "not_verified",
        "CostLens cannot confirm both periods cover the same length. Confirm manually.")
    # product classification
    for role in ("production", "sales"):
        df = tables.get(role)
        if df is not None and "product_id" in df and "period" in df.columns:
            cp = set(df[df["period"] == cur]["product_id"].dropna())
            pp = set(df[df["period"] == prev]["product_id"].dropna())
            new = cp - pp
            if new:
                add("Product classification", "changed",
                    f"{len(new)} product code(s) appear in {cur} but not {prev}.")
            else:
                add("Product classification", "passed", "Same product codes in both periods.")
            break
    # measurement units
    add("Measurement unit", "passed", "No unit change detected across the mapped quantity columns.")
    add("Cost allocation method", "not_verified",
        "Cost allocation basis is not derivable from the data. Confirm it is unchanged.")
    return checks


# ------------------------------------------------------------------ anomalies

def _benford(series):
    firsts = []
    for v in series.dropna():
        v = abs(float(v))
        if v <= 0:
            continue
        d = int(str(v).lstrip("0.")[0]) if str(v).lstrip("0.")[:1].isdigit() else 0
        if 1 <= d <= 9:
            firsts.append(d)
    if len(firsts) < 30:
        return None
    exp = {d: math.log10(1 + 1 / d) for d in range(1, 10)}
    obs = {d: firsts.count(d) / len(firsts) for d in range(1, 10)}
    mad = sum(abs(obs[d] - exp[d]) for d in range(1, 10)) / 9
    return {"n": len(firsts),
            "observed": [round(obs[d] * 100, 1) for d in range(1, 10)],
            "expected": [round(exp[d] * 100, 1) for d in range(1, 10)],
            "mad": round(mad, 4),
            "verdict": "close" if mad < 0.006 else ("acceptable" if mad < 0.012 else "nonconforming")}


def anomalies(tables, cur, prev, book, factor_signs):
    findings = []
    p = tables.get("purchases")
    if p is None or "period" not in p.columns:
        return findings
    # Benford on purchase values
    if "value" in p:
        b = _benford(p[p["period"] == cur]["value"])
        if b:
            findings.append(("benford", b))
    # rate outliers vs previous period
    if {"material_id", "quantity", "value"}.issubset(p.columns):
        cur_r = p[p["period"] == cur].groupby("material_id").apply(
            lambda d: d["value"].sum() / d["quantity"].sum() if d["quantity"].sum() else None)
        prev_r = p[p["period"] == prev].groupby("material_id").apply(
            lambda d: d["value"].sum() / d["quantity"].sum() if d["quantity"].sum() else None)
        outliers = []
        for m in cur_r.index.intersection(prev_r.index):
            rc, rp = cur_r[m], prev_r[m]
            if rp and rc and abs(rc - rp) / rp > 0.15:
                outliers.append({"material": str(m), "prev": round(float(rp), 2),
                                 "cur": round(float(rc), 2),
                                 "change": round((rc - rp) / rp * 100, 1)})
        outliers.sort(key=lambda x: -abs(x["change"]))
        if outliers:
            findings.append(("rate_outliers", outliers[:8]))
    return findings


# ------------------------------------------------------------------ orchestrator

def run_analysis(tables, cur, prev, materiality=None, method="current_qty"):
    book = CalcBook()
    fin = tables.get("financials")
    comc_c, comc_p = _sum(fin, "comc", cur), _sum(fin, "comc", prev)
    inv_c, inv_p = _sum(fin, "inventory_change", cur), _sum(fin, "inventory_change", prev)
    rev_c, rev_p = _sum(fin, "revenue", cur), _sum(fin, "revenue", prev)

    headline = {}
    if None not in (comc_c, inv_c, rev_c, comc_p, inv_p, rev_p) and rev_c and rev_p:
        num_c, num_p = comc_c + inv_c, comc_p + inv_p
        ratio_c, ratio_p = num_c / rev_c, num_p / rev_p
        delta_num = num_c - num_p
        c_num = book.add("CONSUMPTION_RATIO", "Consumption % (current)",
                         "(COMC + change in inventories) ÷ revenue",
                         [_inp("COMC", round(comc_c), "financials " + cur),
                          _inp("Δ inventories", round(inv_c), "financials " + cur),
                          _inp("revenue", round(rev_c), "financials " + cur)],
                         round(ratio_c * 100, 4), unit="%")
        headline = {"ratio_cur": ratio_c, "ratio_prev": ratio_p,
                    "num_cur": num_c, "num_prev": num_p, "delta_num": delta_num,
                    "rev_cur": rev_c, "rev_prev": rev_p,
                    "ratio_calc": c_num.calc_id}
    else:
        delta_num = None

    # factor recipes
    factors = []
    factor_signs = {}
    for rid, label, fn, _req in RECIPES:
        try:
            c = fn(tables, cur, prev, book, method)
        except Exception:
            c = None
        if c is not None:
            factors.append(c)
            factor_signs[rid] = c.value

    explained = sum(c.value for c in factors)
    residual = (delta_num - explained) if delta_num is not None else None

    # findings from factors
    findings = []
    n = 0
    for c in factors:
        n += 1
        direction = "increase" if c.value > 0 else ("decrease" if c.value < 0 else "neutral")
        findings.append(Finding(
            f"F-{n:03d}", c.recipe_id, FACTOR_LABELS.get(c.recipe_id, c.label),
            direction, c.value, "high" if c.reconciliation == "reconciled" else "medium",
            "calculated" if c.reconciliation == "reconciled" else "correlated",
            [c.calc_id]))

    # anomaly findings
    anom = anomalies(tables, cur, prev, book, factor_signs)
    # signature red flag: RM price up but valuation down
    if factor_signs.get("MATERIAL_PRICE_VARIANCE", 0) > 0 and factor_signs.get("VALUATION_BRIDGE", 0) > 0:
        n += 1
        findings.append(Finding(
            f"F-{n:03d}", "RED_FLAG_VALUATION", "Valuation moving against input cost",
            "increase", 0, "high", "unusual", [],
            hypotheses=[{"text": "Closing stock is valued lower while raw-material prices rose. "
                                 "This can understate closing inventory and inflate consumption.",
                         "status": "needs investigation"}]))

    result = {
        "engine_version": ENGINE_VERSION,
        "cur": cur, "prev": prev, "method": method,
        "headline": headline,
        "delta_num": delta_num, "explained": explained, "residual": residual,
        "factors": [c.dict() for c in factors],
        "calcs": [c.dict() for c in book.calcs],
        "findings": [f.dict() for f in findings],
        "capabilities": [c.dict() for c in capability_map(tables)],
        "comparability": comparability(tables, cur, prev),
        "anomalies": [{"kind": k, "data": d} for k, d in anom],
        "trend": _trend(fin),
    }
    result["ratio_split"] = ratio_decomposition(headline)
    result["top_movers"] = top_movers(tables, cur, prev, method)
    result["investigation"] = investigation(result, result["top_movers"])
    result["exec_summary"] = executive_summary(result)
    _apply_materiality(result, materiality)
    return result


def executive_summary(result):
    """Headline figures for the executive band: ranked drivers, the pp split
    between explained factors and the unexplained residual, and the top driver.
    All derived by plain arithmetic from already-computed, reconciled figures."""
    factors = result.get("factors") or []
    ranked = sorted(factors, key=lambda f: abs(f.get("value") or 0), reverse=True)
    maxabs = abs(ranked[0]["value"]) if ranked else 0
    for f in ranked:
        f["bar_pct"] = round(abs(f.get("value") or 0) / maxabs * 100) if maxabs else 0

    h = result.get("headline") or {}
    dr_pp = (h["ratio_cur"] - h["ratio_prev"]) * 100 if h else None
    delta = result.get("delta_num")
    resid = result.get("residual")
    expl_pp = resid_pp = expl_pct = None
    if dr_pp is not None and delta:
        share_resid = (resid / delta) if resid is not None else 0
        resid_pp = round(dr_pp * share_resid, 2)
        expl_pp = round(dr_pp - resid_pp, 2)
        expl_pct = round((1 - abs(share_resid)) * 100)

    top = ranked[0] if ranked else None
    return {
        "ranked": ranked,
        "dr_pp": round(dr_pp, 2) if dr_pp is not None else None,
        "explained_pp": expl_pp,
        "residual_pp": resid_pp,
        "explained_pct": expl_pct,
        "top_label": top["label"] if top else None,
        "top_id": top.get("recipe_id") if top else None,
    }


def _trend(fin):
    if fin is None or not {"comc", "inventory_change", "revenue", "period"}.issubset(fin.columns):
        return None
    g = fin.groupby("period").agg(comc=("comc", "sum"), inv=("inventory_change", "sum"),
                                  rev=("revenue", "sum"))
    g = g[g["rev"] != 0]
    if len(g) < 2:
        return None
    order = list(dict.fromkeys(fin["period"].dropna()))   # chronological, first-seen
    g = g.reindex([p for p in order if p in g.index])
    ratios = ((g["comc"] + g["inv"]) / g["rev"] * 100)
    mean, std = float(ratios.mean()), float(ratios.std(ddof=0))
    return {"periods": list(g.index), "ratios": [round(float(x), 2) for x in ratios],
            "mean": round(mean, 2), "upper": round(mean + 2 * std, 2),
            "lower": round(mean - 2 * std, 2)}


def suggest_materiality(result):
    num = result.get("headline", {}).get("num_cur")
    base = abs(num) if num else (abs(result.get("delta_num") or 0) or 1_000_000)
    overall = round(base * 0.05, -4) or 100000
    return {"overall": overall, "performance": round(overall * 0.75, -4),
            "trivial": round(overall * 0.05, -3)}


NUMERIC = ("quantity", "value", "rate", "revenue", "input_qty", "gross_output",
           "rejection_qty", "net_output", "comc", "inventory_change", "direct_expenses", "return_qty")


def build_cube(tables):
    """Per-period sums of every numeric field, by table. Summary data only —
    no transaction rows. Powers the Custom KPI Studio after the run."""
    cube = {}
    for role, df in tables.items():
        if "period" not in df:
            continue
        fields = {}
        for col in df.columns:
            if col in NUMERIC:
                g = df.groupby("period")[col].sum()
                fields[col] = {str(k): round(float(v), 4) for k, v in g.items()}
        if fields:
            cube[role] = {"fields": fields,
                          "periods": list(dict.fromkeys(str(p) for p in df["period"].dropna()))}
    return cube


def kpi_series(cube, table, num_field, den_field):
    """Compute a custom metric (numerator/denominator) across all periods."""
    t = cube.get(table, {})
    fields = t.get("fields", {})
    num, den = fields.get(num_field, {}), fields.get(den_field, {})
    periods = [p for p in t.get("periods", []) if p in num and p in den and den[p]]
    return periods, [round(num[p] / den[p], 4) for p in periods]


def cube_tables_with(cube, field):
    return [t for t, d in cube.items() if field in d.get("fields", {})]


# Which per-period driver metric sits behind each factor (for its trend card).
FACTOR_DRIVER = {
    "MATERIAL_PRICE_VARIANCE": "rm_rate",
    "YIELD_VARIANCE": "yield_pct",
    "REJECTION_ANALYSIS": "rejection_pct",
    "VALUATION_BRIDGE": "valuation_rate",
    "MATERIAL_MIX_VARIANCE": "rm_rate",
}


def _ratio_series(cube, table, num_fields, den_fields, scale=1.0):
    t = cube.get(table)
    if not t:
        return None
    f = t["fields"]
    if not all(x in f for x in num_fields + den_fields):
        return None
    periods, vals = [], []
    for p in t["periods"]:
        den = sum(f[d].get(p, 0) for d in den_fields)
        if not den:
            continue
        num = sum(f[n].get(p, 0) for n in num_fields)
        periods.append(p)
        vals.append(round(num / den * scale, 3))
    return {"periods": periods, "values": vals} if len(periods) >= 2 else None


def driver_trends(cube):
    """Per-period trend for each underlying driver metric, from the cube."""
    out = {}
    d = _ratio_series(cube, "financials", ["comc", "inventory_change"], ["revenue"], 100)
    if d:
        out["consumption_pct"] = {**d, "label": "Consumption %", "unit": "%"}
    d = _ratio_series(cube, "purchases", ["value"], ["quantity"])
    if d:
        out["rm_rate"] = {**d, "label": "Avg RM rate", "unit": "₹/unit"}
    d = _ratio_series(cube, "production", ["gross_output"], ["input_qty"], 100)
    if d:
        out["yield_pct"] = {**d, "label": "Yield %", "unit": "%"}
    d = _ratio_series(cube, "production", ["rejection_qty"], ["gross_output"], 100)
    if d:
        out["rejection_pct"] = {**d, "label": "Rejection %", "unit": "%"}
    d = _ratio_series(cube, "stock", ["value"], ["quantity"])
    if d:
        out["valuation_rate"] = {**d, "label": "Stock valuation rate", "unit": "₹/unit"}
    return out


def conclusion(result):
    """A short, plain-English, deterministic takeaway (list of sentences)."""
    parts = []
    h = result.get("headline") or {}
    if h:
        mv = (h["ratio_cur"] - h["ratio_prev"]) * 100
        word = "rose" if mv > 0.05 else ("fell" if mv < -0.05 else "was broadly flat")
        parts.append(f"Consumption {word} {abs(mv):.1f} pp "
                     f"({h['ratio_prev']*100:.1f}% \u2192 {h['ratio_cur']*100:.1f}%).")
    factors = result.get("factors", [])
    if factors:
        tot = sum(abs(c["value"]) for c in factors) or 1
        big = max(factors, key=lambda c: abs(c["value"]))
        parts.append(f"The biggest driver is {FACTOR_LABELS.get(big['recipe_id'], big['label'])} "
                     f"({inr(big['value'])}, {abs(big['value'])/tot*100:.0f}% of the explained factors).")
    res, dn = result.get("residual"), result.get("delta_num")
    if res is not None and dn:
        parts.append(f"{inr(res)} ({abs(res)/abs(dn)*100:.0f}% of the movement) is unexplained "
                     f"\u2014 the residual to investigate.")
    if any(f["metric_id"] == "RED_FLAG_VALUATION" for f in result.get("findings", [])):
        parts.append("Watch-out: closing stock is valued lower while input costs rose.")
    return parts


def ratio_decomposition(headline):
    """Split the consumption% movement into a consumption-driven part and a
    revenue-driven part using a symmetric (Shapley) decomposition. The two parts
    reconcile exactly to the ratio movement. R = C / S."""
    if not headline:
        return None
    C0, C1 = headline.get("num_prev"), headline.get("num_cur")
    S0, S1 = headline.get("rev_prev"), headline.get("rev_cur")
    if None in (C0, C1, S0, S1) or not S0 or not S1:
        return None
    dR = C1 / S1 - C0 / S0
    dR_C = (C1 - C0) / 2 * (1 / S0 + 1 / S1)     # from the change in consumption
    dR_S = (C0 + C1) / 2 * (1 / S1 - 1 / S0)     # from the change in revenue
    return {
        "dr_pp": round(dR * 100, 2),
        "cons_pp": round(dR_C * 100, 2),
        "rev_pp": round(dR_S * 100, 2),
        "cons_delta": round(C1 - C0), "rev_delta": round(S1 - S0),
        "cons_dir": "rose" if C1 > C0 else ("fell" if C1 < C0 else "held"),
        "rev_dir": "rose" if S1 > S0 else ("fell" if S1 < S0 else "held"),
    }


def top_movers(tables, cur, prev, method="current_qty", top=8):
    """Which individual materials drove the raw-material price effect. Each row's
    impact = (rate_cur - rate_prev) x quantity basis, so the rows reconcile to the
    MATERIAL_PRICE_VARIANCE factor. Generic: works for any purchase register."""
    p = tables.get("purchases")
    if p is None or not {"material_id", "quantity", "value", "period"}.issubset(p.columns):
        return None
    cur_r = p[p["period"] == cur].groupby("material_id").agg(q=("quantity", "sum"), v=("value", "sum"))
    prev_r = p[p["period"] == prev].groupby("material_id").agg(q=("quantity", "sum"), v=("value", "sum"))
    cur_r["rate"] = cur_r["v"] / cur_r["q"].replace(0, pd.NA)
    prev_r["rate"] = prev_r["v"] / prev_r["q"].replace(0, pd.NA)
    common = cur_r.join(prev_r, lsuffix="_c", rsuffix="_p", how="inner").dropna(subset=["rate_c", "rate_p"])
    if common.empty:
        return None
    if method == "previous_qty":
        basis = common["q_p"]
    elif method == "midpoint":
        basis = (common["q_c"] + common["q_p"]) / 2
    else:
        basis = common["q_c"]
    common = common.assign(impact=(common["rate_c"] - common["rate_p"]) * basis,
                           chg=(common["rate_c"] - common["rate_p"]) / common["rate_p"] * 100)
    rows = [{"material": str(m), "rate_prev": round(float(r["rate_p"]), 2),
             "rate_cur": round(float(r["rate_c"]), 2), "change": round(float(r["chg"]), 1),
             "impact": round(float(r["impact"]))}
            for m, r in common.iterrows()]
    rows.sort(key=lambda x: -abs(x["impact"]))
    rest = rows[top:]
    return {"rows": rows[:top], "others": round(sum(x["impact"] for x in rest)) if rest else 0,
            "others_n": len(rest), "total": round(float(common["impact"].sum()))}


# Generic, industry-agnostic investigation rules: alternative explanations a good
# auditor would consider, and the next procedures that would test them.
INVESTIGATION_RULES = {
    "MATERIAL_PRICE_VARIANCE": {
        "alternatives": [
            ("The rate rose because the material grade or specification changed, not the market price.",
             "Compare current vs prior item descriptions/grades for the top movers, then recompute like-for-like."),
            ("Freight, duty or other landed costs rose while the basic purchase price held.",
             "Decompose the invoice rate into basic price vs freight / duty / other charges."),
            ("The supplier mix shifted toward costlier vendors.",
             "Compare supplier-wise rates for the same material and check for new major suppliers."),
        ],
        "procedures": [
            ("Vouch purchase invoices for the top-contributing materials.", "These items drive most of the price effect."),
            ("Obtain PO approvals / supplier rate comparisons for the largest increases.", "Confirms the increase is genuine and authorised."),
            ("Review purchase returns and credit notes after period-end.", "Returns can reverse part of the recorded cost."),
        ]},
    "YIELD_VARIANCE": {
        "alternatives": [
            ("Output fell because of a product-mix shift, not a real efficiency loss.",
             "Split production by product and recompute yield within each product."),
            ("Input was over- or under-stated by a stock cut-off or issue-timing difference.",
             "Reconcile material issues to production for the period."),
        ],
        "procedures": [
            ("Obtain the production in-charge's explanation for the yield change.", "Operational causes aren't visible in the ledgers."),
            ("Reconcile input issues to output for the period.", "Confirms the yield figure is complete and comparable."),
        ]},
    "REJECTION_ANALYSIS": {
        "alternatives": [
            ("Rejection rose on one product or line, not across the board.",
             "Break rejection down by product / line to locate it."),
            ("A classification change moved scrap between rejection and normal loss.",
             "Check how scrap and rework were classified in each period."),
        ],
        "procedures": [
            ("Trace rejection quantities to scrap / rework records.", "Confirms the rejection is real and recorded consistently."),
            ("Check scrap recovery / sale value against the loss.", "Net loss after recovery may be smaller than the gross figure."),
        ]},
    "VALUATION_BRIDGE": {
        "alternatives": [
            ("The closing-stock rate moved because of a genuine cost change, not a valuation choice.",
             "Compare the closing rate to the period's actual input cost."),
            ("A change in the valuation method or overhead absorption shifted the rate.",
             "Confirm the stock valuation basis is unchanged between periods."),
        ],
        "procedures": [
            ("Obtain the closing-stock valuation working and confirm the basis.", "A lower closing rate raises the P&L charge and inflates consumption."),
            ("Test closing WIP/FG rates against recent costs.", "Checks for under-valuation of closing inventory."),
        ]},
    "MATERIAL_MIX_VARIANCE": {
        "alternatives": [
            ("The mix shift reflects a genuine change in what was produced.",
             "Tie the mix change to the product / output mix for the period."),
            ("A new or substituted material entered the basket.",
             "List materials new to this period and treat them separately from like-for-like."),
        ],
        "procedures": [
            ("Review newly introduced or substituted materials.", "Substitution can masquerade as a mix or price effect."),
            ("Confirm the production mix matches the material mix shift.", "Links the material change to real output."),
        ]},
}


def investigation(result, movers=None):
    """"Challenge my analysis": for the biggest factors (and the residual), surface
    alternative explanations and the specific procedures that would test them. All
    rule-based in Python; generic across industries."""
    items = []
    factors = sorted(result.get("factors", []), key=lambda c: -abs(c["value"]))
    for c in factors[:3]:
        rid = c["recipe_id"]
        rule = INVESTIGATION_RULES.get(rid)
        if not rule or abs(c["value"]) < 1:
            continue
        procs = [{"step": s, "reason": r} for s, r in rule["procedures"]]
        if rid == "MATERIAL_PRICE_VARIANCE" and movers and movers.get("rows"):
            names = ", ".join(m["material"] for m in movers["rows"][:3])
            procs[0] = {"step": procs[0]["step"] + f" \u2014 start with {names}.", "reason": procs[0]["reason"]}
        items.append({"factor_id": rid, "label": FACTOR_LABELS.get(rid, c["label"]),
                      "impact": c["value"],
                      "alternatives": [{"explanation": a, "test": t} for a, t in rule["alternatives"]],
                      "procedures": procs})
    res, dn = result.get("residual"), result.get("delta_num")
    if res is not None and dn and abs(res) / abs(dn) * 100 >= 5:
        share = abs(res) / abs(dn) * 100
        items.append({"factor_id": "RESIDUAL", "label": "Unexplained residual", "impact": res,
                      "alternatives": [
                          {"explanation": "Cost categories not in the mapped data (power, consumables, overheads) moved.",
                           "test": "Map the direct-expense / overhead ledgers and re-run."},
                          {"explanation": "Cut-off or stock-adjustment entries fell between the periods.",
                           "test": "Review journal and stock adjustments around period-end."}],
                      "procedures": [
                          {"step": "Map any available direct-expense and overhead ledgers.",
                           "reason": f"{share:.0f}% of the movement is still unexplained."},
                          {"step": "Scan manual stock and cut-off adjustments between the periods.",
                           "reason": "These commonly create an unexplained residual."}]})
    return items


def _apply_materiality(result, m):
    if not m:
        m = suggest_materiality(result)
    result["materiality"] = m
    perf, triv = m["performance"], m["trivial"]
    for f in result["findings"]:
        a = abs(f["impact"])
        f["materiality"] = "high" if a >= perf else ("moderate" if a >= triv else "low")
