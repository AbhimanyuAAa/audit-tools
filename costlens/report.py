"""Excel workpaper export for a CostLens analysis.

The workbook mirrors the on-screen investigation: summary + bridge (with a live
SUM formula), findings with uncertainty labels, the full calculation lineage,
the capability map, comparability, anomalies, and the audit-replay record.
"""
from __future__ import annotations

import io

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

NAVY = "0F2740"
HEAD = PatternFill("solid", fgColor=NAVY)
HEADF = Font(color="FFFFFF", bold=True)
BOLD = Font(bold=True)
THIN = Border(*(Side(style="thin", color="DDDDDD"),) * 4)
WRAP = Alignment(wrap_text=True, vertical="top")

# Formula-injection guard for strings that come from an uploaded file or user
# input (client label, material codes): if they start with =, +, -, @ openpyxl
# would write a live formula. Force string type so they stay literal text.
_RISKY = "=+-@\t\r"


def _text(cell):
    """Neutralise a cell whose value could be read as a spreadsheet formula."""
    if isinstance(cell.value, str) and cell.value[:1] in _RISKY:
        cell.data_type = "s"
    return cell


def _hdr(ws, row, cols):
    for i, c in enumerate(cols, 1):
        cell = ws.cell(row=row, column=i, value=c)
        cell.fill, cell.font = HEAD, HEADF


def _fmt_inr(x):
    try:
        x = round(float(x))
    except (TypeError, ValueError):
        return ""
    return ("-₹" if x < 0 else "₹") + f"{abs(x):,}"


def workpaper(analysis, result) -> bytes:
    wb = openpyxl.Workbook()

    # ---- Summary
    ws = wb.active
    ws.title = "Summary"
    ws["A1"] = "CostLens — Consumption investigation"
    ws["A1"].font = Font(bold=True, size=14)
    _text(ws.cell(row=2, column=1, value=analysis.client_label))
    ws["A3"] = f"{result['prev']} → {result['cur']}   ·   engine v{result['engine_version']}"
    h = result.get("headline") or {}
    r = 5
    if h:
        for label, val in [("Consumption % — previous", f"{h['ratio_prev']*100:.2f}%"),
                           ("Consumption % — current", f"{h['ratio_cur']*100:.2f}%"),
                           ("Movement", f"{(h['ratio_cur']-h['ratio_prev'])*100:+.2f} pp"),
                           ("Numerator movement", _fmt_inr(h["delta_num"]))]:
            ws.cell(row=r, column=1, value=label).font = BOLD
            ws.cell(row=r, column=2, value=val)
            r += 1
    r += 1
    ws.cell(row=r, column=1, value="Consumption bridge").font = Font(bold=True, size=12)
    r += 1
    _hdr(ws, r, ["Factor", "Impact (₹)"])
    first = r + 1
    for f in result["factors"]:
        r += 1
        ws.cell(row=r, column=1, value=f["label"])
        ws.cell(row=r, column=2, value=round(f["value"]))
    r += 1
    ws.cell(row=r, column=1, value="Explained total").font = BOLD
    ws.cell(row=r, column=2, value=f"=SUM(B{first}:B{r-1})").font = BOLD
    if result.get("residual") is not None:
        r += 1
        ws.cell(row=r, column=1, value="Unexplained residual").font = BOLD
        ws.cell(row=r, column=2, value=round(result["residual"])).font = BOLD
    ws.column_dimensions["A"].width = 34
    ws.column_dimensions["B"].width = 20

    # ---- Findings
    ws = wb.create_sheet("Findings")
    _hdr(ws, 1, ["ID", "Finding", "Direction", "Impact (₹)", "Certainty", "Materiality", "Note", "Evidence"])
    for i, f in enumerate(result["findings"], 2):
        ws.cell(row=i, column=1, value=f["finding_id"])
        ws.cell(row=i, column=2, value=f["title"])
        ws.cell(row=i, column=3, value=f["direction"])
        ws.cell(row=i, column=4, value=round(f["impact"]) if f["impact"] else "")
        ws.cell(row=i, column=5, value=f.get("label_text", f["label"]))
        ws.cell(row=i, column=6, value=f.get("materiality", ""))
        ws.cell(row=i, column=7, value=f.get("narrative", "")).alignment = WRAP
        ws.cell(row=i, column=8, value=", ".join(f["evidence"]))
    for col, w in zip("ABCDEFGH", (8, 28, 11, 14, 22, 12, 60, 14)):
        ws.column_dimensions[col].width = w

    # ---- Calculation lineage
    ws = wb.create_sheet("Calculations")
    _hdr(ws, 1, ["Calc ID", "Recipe", "Label", "Formula", "Inputs", "Value", "Unit", "Status"])
    for i, c in enumerate(result["calcs"], 2):
        ws.cell(row=i, column=1, value=c["calc_id"])
        ws.cell(row=i, column=2, value=c["recipe_id"])
        ws.cell(row=i, column=3, value=c["label"])
        ws.cell(row=i, column=4, value=c["formula"]).alignment = WRAP
        ws.cell(row=i, column=5,
                value="\n".join(f"{x['name']}: {x['value']}  ({x['source']})" for x in c["inputs"])).alignment = WRAP
        ws.cell(row=i, column=6, value=round(c["value"], 2))
        ws.cell(row=i, column=7, value=c["unit"])
        ws.cell(row=i, column=8, value=c["reconciliation"])
    for col, w in zip("ABCDEFGH", (10, 24, 24, 42, 44, 16, 8, 12)):
        ws.column_dimensions[col].width = w

    # ---- Capability map
    ws = wb.create_sheet("Capability map")
    _hdr(ws, 1, ["Analysis", "Status", "Reason", "Missing", "Recommendation"])
    for i, c in enumerate(result["capabilities"], 2):
        ws.cell(row=i, column=1, value=c["label"])
        ws.cell(row=i, column=2, value=c["status"])
        ws.cell(row=i, column=3, value=c["reason"]).alignment = WRAP
        ws.cell(row=i, column=4, value=", ".join(c["missing"]))
        ws.cell(row=i, column=5, value=c["recommend"]).alignment = WRAP
    for col, w in zip("ABCDE", (26, 13, 40, 24, 44)):
        ws.column_dimensions[col].width = w

    # ---- Comparability
    ws = wb.create_sheet("Comparability")
    _hdr(ws, 1, ["Check", "Status", "Detail"])
    for i, c in enumerate(result["comparability"], 2):
        ws.cell(row=i, column=1, value=c["check"])
        ws.cell(row=i, column=2, value=c["status"])
        ws.cell(row=i, column=3, value=c["detail"]).alignment = WRAP
    for col, w in zip("ABC", (26, 14, 60)):
        ws.column_dimensions[col].width = w

    # ---- Cost vs revenue split
    rs = result.get("ratio_split")
    if rs:
        ws = wb.create_sheet("Cost vs revenue")
        ws["A1"] = "Why the consumption % moved — cost or revenue?"
        ws["A1"].font = Font(bold=True, size=12)
        _hdr(ws, 3, ["Source", "Effect on ratio (pp)", "Underlying move (₹)"])
        ws.cell(row=4, column=1, value="From consumption")
        ws.cell(row=4, column=2, value=rs["cons_pp"])
        ws.cell(row=4, column=3, value=rs["cons_delta"])
        ws.cell(row=5, column=1, value="From revenue")
        ws.cell(row=5, column=2, value=rs["rev_pp"])
        ws.cell(row=5, column=3, value=rs["rev_delta"])
        ws.cell(row=6, column=1, value="Net ratio movement").font = BOLD
        ws.cell(row=6, column=2, value="=SUM(B4:B5)").font = BOLD
        ws.cell(row=8, column=1, value="Method: symmetric (Shapley) decomposition of R = C / S; "
                "the two parts reconcile exactly to the ratio movement.").alignment = WRAP
        for col, w in zip("ABC", (24, 22, 24)):
            ws.column_dimensions[col].width = w

    # ---- Material drill-down
    tm = result.get("top_movers")
    if tm and tm.get("rows"):
        ws = wb.create_sheet("Material drill-down")
        ws["A1"] = f"Which materials moved the price effect ({_fmt_inr(tm['total'])})"
        ws["A1"].font = Font(bold=True, size=12)
        _hdr(ws, 3, ["Material", "Prev rate", "Current rate", "Change %", "₹ impact"])
        row = 4
        for m in tm["rows"]:
            _text(ws.cell(row=row, column=1, value=m["material"]))
            ws.cell(row=row, column=2, value=m["rate_prev"])
            ws.cell(row=row, column=3, value=m["rate_cur"])
            ws.cell(row=row, column=4, value=m["change"])
            ws.cell(row=row, column=5, value=m["impact"])
            row += 1
        if tm.get("others_n"):
            ws.cell(row=row, column=1, value=f"+ {tm['others_n']} other materials").font = BOLD
            ws.cell(row=row, column=5, value=tm["others"]).font = BOLD
        for col, w in zip("ABCDE", (20, 14, 14, 12, 18)):
            ws.column_dimensions[col].width = w

    # ---- Investigation plan (Challenge my analysis)
    inv = result.get("investigation")
    if inv:
        ws = wb.create_sheet("Investigation plan")
        ws["A1"] = "Challenge this analysis — alternatives & next steps"
        ws["A1"].font = Font(bold=True, size=12)
        _hdr(ws, 3, ["Driver", "Type", "Point", "Test / reason"])
        row = 4
        for it in inv:
            for a in it["alternatives"]:
                ws.cell(row=row, column=1, value=it["label"])
                ws.cell(row=row, column=2, value="Alternative explanation")
                ws.cell(row=row, column=3, value=a["explanation"]).alignment = WRAP
                ws.cell(row=row, column=4, value=a["test"]).alignment = WRAP
                row += 1
            for p in it["procedures"]:
                ws.cell(row=row, column=1, value=it["label"])
                ws.cell(row=row, column=2, value="Procedure")
                ws.cell(row=row, column=3, value=p["step"]).alignment = WRAP
                ws.cell(row=row, column=4, value=p["reason"]).alignment = WRAP
                row += 1
        for col, w in zip("ABCD", (22, 22, 50, 50)):
            ws.column_dimensions[col].width = w

    # ---- Audit replay
    ws = wb.create_sheet("Audit replay")
    rep = analysis.replay() if hasattr(analysis, "replay") else {}
    ws["A1"] = "Audit replay record"
    ws["A1"].font = BOLD
    row = 3
    for k, v in rep.items():
        ws.cell(row=row, column=1, value=k).font = BOLD
        ws.cell(row=row, column=2, value=v if isinstance(v, str) else str(v)).alignment = WRAP
        row += 1
    ws.column_dimensions["A"].width = 24
    ws.column_dimensions["B"].width = 80

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()
