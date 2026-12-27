"""Synthetic demo datasets with planted stories.

Two businesses of deliberately different shape (column names, units, sheet
layout) so the same engine proves it adapts. No real client data is ever used.

Foundry story  : latest quarter has an RM price spike, a yield slip, higher
                 rejection, and WIP/FG valued lower while input cost rose
                 (the signature valuation-against-cost red flag).
Textile story  : cotton price up and a shift to finer (costlier) counts.
"""
from __future__ import annotations

import io
import random

import openpyxl

QUARTERS = ["Q1 23-24", "Q2 23-24", "Q3 23-24", "Q4 23-24",
            "Q1 24-25", "Q2 24-25", "Q3 24-25", "Q4 24-25"]
DEMO_CUR, DEMO_PREV = "Q4 24-25", "Q3 24-25"       # story sits in the latest quarter


def _book(sheets: dict[str, tuple[list[str], list[list]]]) -> bytes:
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    for name, (header, rows) in sheets.items():
        ws = wb.create_sheet(name[:31])
        ws.append(header)
        for r in rows:
            ws.append(r)
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


# ------------------------------------------------------------------ foundry

def foundry() -> bytes:
    rnd = random.Random(7)
    materials = [
        ("70000050", "BORINGS - GREY", "GREY", 36.2),
        ("70000030", "SCRAP HMS - GREY", "GREY", 40.0),
        ("70000040", "SCRAP LMS - SG", "SG", 43.2),
        ("70000052", "BORINGS- SG", "SG", 39.0),
        ("70000130", "COPPER", "ALLOY", 787.0),
        ("70000020", "PIG IRON - SG", "SG", 49.5),
        ("70000070", "FR.SIL.MAG.ALLOY", "ALLOY", 157.0),
        ("70000200", "INOCULIN BACAL", "ALLOY", 154.0),
        ("70000118", "AC-04 CARBON RAISER", "GREY", 42.3),
        ("70000060", "FERRO SILICON", "ALLOY", 103.0),
        ("70000127", "CARBON ADDITIVE CAC", "SG", 42.8),
        ("70000080", "FERRO MANGANESE", "ALLOY", 80.0),
    ]
    mix = [0.30, 0.17, 0.11, 0.06, 0.004, 0.035, 0.005, 0.005, 0.02, 0.009, 0.015, 0.006]
    mix = [m / sum(mix) for m in mix]

    pur_h = ["Qtr", "Material Code", "Material Name", "Grade", "Supplier", "Qty (Kgs)", "Purchase Value"]
    iss_h = ["Qtr", "Material Code", "Material Name", "Issued Qty (Kgs)"]
    prod_h = ["Qtr", "Product Code", "Input (Kgs)", "Gross Castings", "Rejection"]
    sal_h = ["Qtr", "Product Code", "Qty Sold (Tonne)", "Revenue"]
    stk_h = ["Qtr", "Type", "Item", "Qty", "Value"]
    fin_h = ["Qtr", "Cost of Materials Consumed", "Change in Inventories",
             "Revenue from Operations", "Direct Expenses"]
    pur, iss, prod, sal, stk, fin = [], [], [], [], [], []

    prev_close = None
    for qi, q in enumerate(QUARTERS):
        cur = q == DEMO_CUR
        drift = 1 + 0.01 * qi + rnd.uniform(-0.004, 0.004)
        yield_q = 0.618 - (0.018 if cur else 0) + rnd.uniform(-0.002, 0.002)
        rej_rate = 0.046 + (0.009 if cur else 0) + rnd.uniform(-0.001, 0.001)
        val_factor = (0.87 if cur else 1.0)         # valuation rate drop in cur
        gross = (2150 + qi * 25 + rnd.randint(-20, 20)) * 1000   # good castings, Kgs
        yield_base = 0.618
        inp = gross / yield_q
        normal_inp = gross / yield_base
        rej = gross * rej_rate

        rm_value, base_cost = 0.0, 0.0
        for (code, name, grade, base), w in zip(materials, mix):
            base_rate = base * drift
            rate = base_rate
            if cur and code in ("70000050", "70000030", "70000130"):   # price spike
                rate *= rnd.uniform(1.18, 1.24)
            qty = inp * w * (1 + rnd.uniform(-0.03, 0.03))
            if cur and grade == "SG":
                qty *= 1.06                                  # mix shift toward SG
            rm_value += qty * rate
            base_cost += (normal_inp * w) * base_rate        # cost at normal yield & base rates
            pur.append([q, code, name, grade, f"SUP{int(w*900)%40:02d}", round(qty, 1), round(qty * rate, 2)])
            iss.append([q, code, name, round(qty, 1)])

        prod.append([q, "CAST-ALL", round(inp, 1), round(gross, 1), round(rej, 1)])

        # revenue tracks expected (base) cost at a ~0.42 consumption ratio, growing steadily;
        # it does NOT follow the current-quarter cost anomalies, so they move the ratio.
        rev_total = base_cost / 0.42 * (1 + 0.012 * qi)
        rev = 0.0
        for pc in range(6):
            share = (1 / 6) * (1 + rnd.uniform(-0.05, 0.05))
            amt = rev_total * share
            tonne = (gross / 1000) * share
            rev += amt
            sal.append([q, f"PRD{pc+1:02d}", round(tonne, 2), round(amt, 2)])

        # stock (WIP + FG) — material enough that a valuation-rate change is a visible bar
        wip_qty, fg_qty = 260 + rnd.randint(-15, 15), 190 + rnd.randint(-12, 12)
        wip_rate = 68000 * val_factor * drift
        fg_rate = 6200 * val_factor * drift
        wip_val, fg_val = wip_qty * wip_rate, fg_qty * fg_rate
        stk.append([q, "WIP", "WIP pool", wip_qty, round(wip_val, 2)])
        stk.append([q, "FG", "FG pool", fg_qty, round(fg_val, 2)])

        close = wip_val + fg_val
        inv_change = (prev_close - close) if prev_close is not None else round(rm_value * 0.03, 2)
        prev_close = close
        comc = rm_value
        fin.append([q, round(comc, 2), round(inv_change, 2), round(rev, 2),
                    round(comc * 0.73, 2)])

    return _book({
        "Purchase Register": (pur_h, pur),
        "Material Issues": (iss_h, iss),
        "Production": (prod_h, prod),
        "Sales": (sal_h, sal),
        "Closing Stock": (stk_h, stk),
        "Financials": (fin_h, fin),
    })


# ------------------------------------------------------------------ textile

def textile() -> bytes:
    rnd = random.Random(11)
    fibres = [
        ("C-20", "COTTON", "20s", 210.0),
        ("C-30", "COTTON", "30s", 235.0),
        ("C-40", "COTTON COMBED", "40s", 268.0),
        ("C-60", "COTTON COMBED", "60s", 320.0),
        ("P-30", "POLYESTER", "30s", 150.0),
        ("V-30", "VISCOSE", "30s", 190.0),
    ]
    mix = [0.30, 0.28, 0.14, 0.05, 0.13, 0.10]
    mix = [m / sum(mix) for m in mix]

    pur_h = ["Period", "Fibre Code", "Fibre", "Count", "Mill", "Kg", "Amount"]
    con_h = ["Period", "Fibre Code", "Kg Issued"]
    spin_h = ["Period", "Count", "Input Kg", "Yarn Produced Kg", "Waste Kg"]
    sal_h = ["Period", "Count", "Kg Sold", "Sales Value"]
    stk_h = ["Period", "Category", "Item", "Qty", "Value"]
    pl_h = ["Period", "Material Consumed", "Inventory Movement", "Turnover", "Conversion Cost"]
    pur, con, spin, sal, stk, pl = [], [], [], [], [], []

    prev_close = None
    for qi, q in enumerate(QUARTERS):
        cur = q == DEMO_CUR
        drift = 1 + 0.008 * qi + rnd.uniform(-0.003, 0.003)
        yield_q = 0.92 + rnd.uniform(-0.004, 0.004)
        waste_rate = 1 - yield_q
        produced = 480000 + qi * 5000 + rnd.randint(-4000, 4000)
        inp = produced / yield_q

        rm_value, base_cost = 0.0, 0.0
        for (code, name, count, base), w in zip(fibres, mix):
            base_rate = base * drift
            rate = base_rate
            if cur and name.startswith("COTTON"):
                rate *= rnd.uniform(1.09, 1.13)                 # cotton price up
            ww = w
            if cur and count in ("40s", "60s"):
                ww *= 1.18                                       # shift to finer counts
            qty = inp * ww * (1 + rnd.uniform(-0.03, 0.03))
            rm_value += qty * rate
            base_cost += (inp * w) * base_rate
            pur.append([q, code, name, count, f"MILL{int(w*700)%20:02d}", round(qty, 1), round(qty * rate, 2)])
            con.append([q, code, round(qty, 1)])

        spin.append([q, "ALL", round(inp, 1), round(produced, 1), round(inp - produced, 1)])

        rev_total = base_cost / 0.55 * (1 + 0.010 * qi)
        rev = 0.0
        for (code, name, count, base) in fibres:
            share = (1 / len(fibres)) * (1 + rnd.uniform(-0.05, 0.05))
            amt = rev_total * share
            kg = produced * share
            rev += amt
            sal.append([q, count, round(kg, 1), round(amt, 2)])

        yarn_qty = 30000 + rnd.randint(-3000, 3000)
        yarn_rate = 250 * drift * (0.96 if cur else 1)
        stk.append([q, "WIP", "Yarn in process", yarn_qty, round(yarn_qty * yarn_rate, 2)])
        fg_qty = 12000 + rnd.randint(-1500, 1500)
        fg_rate = 300 * drift * (0.97 if cur else 1)
        stk.append([q, "FG", "Finished yarn", fg_qty, round(fg_qty * fg_rate, 2)])

        close = yarn_qty * yarn_rate + fg_qty * fg_rate
        inv_change = (prev_close - close) if prev_close is not None else round(rm_value * 0.02, 2)
        prev_close = close
        pl.append([q, round(rm_value, 2), round(inv_change, 2), round(rev, 2), round(rm_value * 0.4, 2)])

    return _book({
        "RM Purchases": (pur_h, pur),
        "Consumption": (con_h, con),
        "Spinning": (spin_h, spin),
        "Sales": (sal_h, sal),
        "Stock": (stk_h, stk),
        "P&L Summary": (pl_h, pl),
    })


SAMPLES = {
    "foundry": ("Foundry (engineering castings)", foundry),
    "textile": ("Textile spinning mill", textile),
}
