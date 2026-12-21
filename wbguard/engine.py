"""WorkbookGuard check engine.

Reads an Excel workbook twice (formulas and last-saved values) and runs the
self-review checks a careful senior would run before a working paper goes to
review. Every check returns Finding objects in one common shape.
"""
from __future__ import annotations

import io
import re
from collections import Counter, defaultdict
from dataclasses import dataclass, field, asdict

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter, column_index_from_string, range_boundaries

# ---------------------------------------------------------------- findings

SEVERITY_ORDER = {"high": 0, "medium": 1, "low": 2}

CHECKS = {
    "formula_error": ("Formula error", "high"),
    "short_total": ("Short total", "high"),
    "hardcoded_override": ("Hardcoded override", "high"),
    "plug": ("Plug inside formula", "high"),
    "formula_dna": ("Formula DNA outlier", "high"),
    "disguised_cell": ("Disguised cell", "medium"),
    "external_link": ("External link", "medium"),
    "hidden_sheet": ("Hidden sheet", "medium"),
    "open_item": ("Open item", "medium"),
    "unexplained_hardcode": ("Unexplained hardcode", "medium"),
    "hidden_rows_cols": ("Hidden rows or columns", "low"),
    "wp_header": ("Working paper header", "low"),
}

# When two checks hit the same cell, keep the one listed first.
PRIORITY = ["formula_error", "disguised_cell", "plug", "hardcoded_override",
            "short_total", "formula_dna", "external_link", "unexplained_hardcode",
            "open_item", "hidden_sheet", "hidden_rows_cols", "wp_header"]


@dataclass
class Finding:
    check: str
    sheet: str
    cell: str
    message: str            # senior-style comment (template; AI may rewrite)
    fix: str = ""
    found: str = ""
    expected: str = ""
    impact: float | None = None
    severity: str = ""
    title: str = ""

    def __post_init__(self):
        self.title = self.title or CHECKS[self.check][0]
        self.severity = self.severity or CHECKS[self.check][1]

    @property
    def signature(self) -> str:
        return f"{self.sheet}|{self.cell}|{self.check}"

    def to_dict(self):
        d = asdict(self)
        d["signature"] = self.signature
        return d


def inr(x: float | None) -> str:
    """Format a number the Indian way: 12,34,567."""
    if x is None:
        return ""
    neg = x < 0
    s = f"{abs(round(x)):d}"
    if len(s) > 3:
        head, tail = s[:-3], s[-3:]
        head = re.sub(r"(\d)(?=(\d\d)+$)", r"\1,", head)
        s = head + "," + tail
    return ("-" if neg else "") + "₹" + s


# ---------------------------------------------------------------- formula helpers

REF_RE = re.compile(
    r"(?P<sheet>(?:'[^']+'|[A-Za-z_][\w\.]*)!)?"
    r"(?P<c1>\$?)(?P<col>[A-Z]{1,3})(?P<r1>\$?)(?P<row>\d+)(?![\w(])"
)
STR_RE = re.compile(r'"[^"]*"')
ERRORS = {"#REF!", "#DIV/0!", "#N/A", "#VALUE!", "#NAME?", "#NUM!", "#NULL!"}


def strip_strings(f: str) -> str:
    return STR_RE.sub('""', f)


def dna(formula: str, row: int, col: int) -> str:
    """Relative 'DNA' of a formula: =D10*E10 in F10 -> =RC[-2]*RC[-1]."""
    f = strip_strings(formula)

    def sub(m):
        sheet = m.group("sheet") or ""
        c = column_index_from_string(m.group("col"))
        r = int(m.group("row"))
        cs = f"C{c}" if m.group("c1") else (f"C[{c - col}]" if c != col else "C")
        rs = f"R{r}" if m.group("r1") else (f"R[{r - row}]" if r != row else "R")
        return f"{sheet}{rs}{cs}"

    return REF_RE.sub(sub, f).replace(" ", "").upper()


def undna(d: str, row: int, col: int) -> str:
    """Turn DNA back into an A1 formula for a given cell."""
    def sub(m):
        rs, cs = m.group(2), m.group(3)
        if rs.startswith("R["):
            r = row + int(rs[2:-1])
        elif rs == "R":
            r = row
        else:
            r = int(rs[1:])
        if cs.startswith("C["):
            c = col + int(cs[2:-1])
        elif cs == "C":
            c = col
        else:
            c = int(cs[1:])
        dol_r = "" if rs.startswith("R[") or rs == "R" else "$"
        dol_c = "" if cs.startswith("C[") or cs == "C" else "$"
        return f"{m.group(1) or ''}{dol_c}{get_column_letter(c)}{dol_r}{r}"
    return re.sub(r"((?:'[^']+'|[A-Za-z_][\w\.]*)!)?(R(?:\[-?\d+\]|\d+)?)(C(?:\[-?\d+\]|\d+)?)(?![A-Z(])", sub, d)


def is_aggregate(formula: str) -> bool:
    return bool(re.match(r"^=\s*(SUM|SUBTOTAL|AGGREGATE)\s*\(", formula, re.I))


class Evaluator:
    """Tiny evaluator for simple arithmetic formulas using cached values.

    Supports + - * / ^, parentheses, cell references and ROUND/ABS/MIN/MAX/SUM.
    Returns None for anything it cannot evaluate safely.
    """
    FUNCS = {"ROUND": lambda x, n=0: round(x, int(n)), "ABS": abs,
             "MIN": lambda *a: min(a), "MAX": lambda *a: max(a), "SUM": lambda *a: sum(a)}

    def __init__(self, wbv, default_sheet):
        self.wbv, self.sheet = wbv, default_sheet

    def value(self, sheet, ref):
        sheet = sheet.strip("'") if sheet else self.sheet
        try:
            v = self.wbv[sheet][ref.replace("$", "")].value
        except KeyError:
            return None
        if v is None:
            return 0
        return v if isinstance(v, (int, float)) else None

    def __call__(self, formula: str):
        f = strip_strings(formula).lstrip("=")
        if '"' in f or ":" in f:
            return None
        vals = []

        def sub(m):
            v = self.value((m.group("sheet") or "").rstrip("!"), m.group(0).split("!")[-1])
            vals.append(v)
            return f"({v})"
        expr = REF_RE.sub(sub, f)
        if any(v is None for v in vals):
            return None
        expr = expr.replace("^", "**")
        if not re.fullmatch(r"[\d\.\s\+\-\*/\(\),A-Z]*", expr):
            return None
        for name in re.findall(r"[A-Z]+", expr):
            if name not in self.FUNCS:
                return None
        try:
            return float(eval(expr, {"__builtins__": {}}, dict(self.FUNCS)))
        except Exception:
            return None


# ---------------------------------------------------------------- the scan

@dataclass
class ScanResult:
    findings: list[Finding] = field(default_factory=list)
    sheets: list[dict] = field(default_factory=list)   # name, state, formulas, verdict
    stats: dict = field(default_factory=dict)


def num(v):
    return isinstance(v, (int, float)) and not isinstance(v, bool)


def scan_workbook(data: bytes, filename: str = "") -> ScanResult:
    keep_vba = filename.lower().endswith(".xlsm")
    wbf = load_workbook(io.BytesIO(data), keep_vba=keep_vba)
    wbv = load_workbook(io.BytesIO(data), data_only=True)
    out: list[Finding] = []
    sheets_info = []
    total_formulas = 0
    cached_missing = 0

    for ws in wbf.worksheets:
        wv = wbv[ws.title]
        ev = Evaluator(wbv, ws.title)
        info = {"name": ws.title, "state": ws.sheet_state, "formulas": 0, "cells": 0}

        # --- hidden sheet
        if ws.sheet_state != "visible":
            very = ws.sheet_state == "veryHidden"
            out.append(Finding(
                "hidden_sheet", ws.title, "",
                f"The sheet '{ws.title}' is {'very hidden (it does not even show in the Unhide menu)' if very else 'hidden'}."
                f" Anything it feeds into your totals is invisible to whoever reads this file.",
                fix="Unhide it and either show the working openly or delete it if it is not needed.",
                severity="high" if very else "medium"))

        cells = {}  # (r,c) -> (formula_or_value, cached)
        for row in ws.iter_rows():
            for c in row:
                if c.value is None:
                    continue
                cells[(c.row, c.column)] = c
        info["cells"] = len(cells)

        formulas = {k: c for k, c in cells.items() if isinstance(c.value, str) and c.value.startswith("=")}
        info["formulas"] = len(formulas)
        total_formulas += len(formulas)
        for (r, cidx), c in formulas.items():
            if wv.cell(r, cidx).value is None:
                cached_missing += 1

        # --- formula errors (root causes only)
        err_cells = {}
        for (r, cidx), c in cells.items():
            v = wv.cell(r, cidx).value
            if isinstance(v, str) and v in ERRORS:
                err_cells[c.coordinate] = v
        for coord, err in err_cells.items():
            f = ws[coord].value if isinstance(ws[coord].value, str) else ""
            refs = [m.group(0).split("!")[-1].replace("$", "") for m in REF_RE.finditer(strip_strings(f))
                    if not m.group("sheet")]
            if any(r in err_cells for r in refs):
                continue  # downstream of another error
            downstream = sum(1 for k in err_cells if k != coord)
            reason = {"#DIV/0!": "it divides by zero or by an empty cell",
                      "#REF!": "it points to a cell or sheet that no longer exists",
                      "#N/A": "a lookup could not find what it was looking for",
                      "#VALUE!": "it is doing maths on text",
                      "#NAME?": "it uses a name or function Excel does not recognise"}.get(err, "Excel could not calculate it")
            out.append(Finding("formula_error", ws.title, coord,
                               f"{coord} shows {err} because {reason}.",
                               fix="Correct the formula so it calculates cleanly before you hand this over.",
                               found=f"{err}  {f}"))

        # --- per-column analysis
        by_col = defaultdict(dict)
        for (r, cidx), c in cells.items():
            by_col[cidx][r] = c
        for cidx, colcells in by_col.items():
            fcells = {r: c for r, c in colcells.items()
                      if isinstance(c.value, str) and c.value.startswith("=") and not is_aggregate(c.value)}
            if len(fcells) < 5:
                continue
            dnas = {r: dna(c.value, r, cidx) for r, c in fcells.items()}
            counts = Counter(dnas.values())
            major, major_n = counts.most_common(1)[0]
            if major_n / len(fcells) < 0.8:
                continue
            lo, hi = min(fcells), max(fcells)

            def expected_at(r):
                f = "=" + undna(major.lstrip("="), r, cidx)
                return f, ev(f)

            # Formula DNA outliers and plugs
            for r, d in dnas.items():
                if d == major:
                    continue
                c = fcells[r]
                exp_f, exp_v = expected_at(r)
                found_v = wv.cell(r, cidx).value
                impact = (found_v - exp_v) if num(found_v) and exp_v is not None else None
                literals = [float(x) for x in re.findall(r"(?<![A-Z$\d\.])(\d+(?:\.\d+)?)(?![\d:])",
                                                         REF_RE.sub("", strip_strings(c.value)))]
                plugs = [x for x in literals if abs(x) >= 100 and x not in (100, 365, 366, 1000, 100000, 10000000)]
                if plugs:
                    out.append(Finding("plug", ws.title, c.coordinate,
                        f"{c.coordinate} has {', '.join(inr(p).replace('₹', '') for p in plugs)} typed inside the formula. "
                        f"A number buried in a formula is invisible when someone reads the sheet.",
                        fix=f"Take the number out, or move it to its own labelled cell with a source. Expected: {exp_f}",
                        found=c.value, expected=exp_f, impact=impact))
                else:
                    out.append(Finding("formula_dna", ws.title, c.coordinate,
                        f"{c.coordinate} doesn't follow the pattern used by {major_n} of {len(fcells)} cells in column "
                        f"{get_column_letter(cidx)}." + (f" The difference is {inr(impact)}." if impact else
                        " It gives the same answer today only by coincidence, and will break when the inputs change." if impact == 0 else ""),
                        fix=f"Use the same formula as the rest of the column: {exp_f}",
                        found=c.value, expected=exp_f, impact=impact))

            # Hardcoded overrides: typed numbers inside the formula block
            for r in range(lo, hi + 1):
                c = colcells.get(r)
                if c is None or not num(c.value):
                    continue
                exp_f, exp_v = expected_at(r)
                impact = (c.value - exp_v) if exp_v is not None else None
                out.append(Finding("hardcoded_override", ws.title, c.coordinate,
                    f"{c.coordinate} is a typed number ({inr(c.value)}) in a column where every other row is "
                    f"calculated. It will not update if the inputs change."
                    + (f" The formula would give {inr(exp_v)}, a difference of {inr(impact)}." if exp_v is not None else ""),
                    fix=f"Replace it with the formula: {exp_f}",
                    found=inr(c.value), expected=exp_f, impact=impact))

        # --- short totals
        for (r, cidx), c in formulas.items():
            m = re.match(r"^=\s*SUM\(\s*\$?([A-Z]{1,3})\$?(\d+)\s*:\s*\$?([A-Z]{1,3})\$?(\d+)\s*\)", c.value, re.I)
            if not m or m.group(1) != m.group(3):
                continue
            col = column_index_from_string(m.group(1))
            start, end = int(m.group(2)), int(m.group(4))
            last = end
            rr = end + 1
            while rr < r and (wv.cell(rr, col).value is not None or ws.cell(rr, col).value is not None):
                last = rr
                rr += 1
            if last > end:
                missed = sum(v for v in (wv.cell(x, col).value for x in range(end + 1, last + 1)) if num(v))
                out.append(Finding("short_total", ws.title, c.coordinate,
                    f"The total in {c.coordinate} stops at row {end}, but the data runs to row {last}. "
                    f"You've missed {last - end} row{'s' if last - end > 1 else ''} worth {inr(missed)}.",
                    fix=f"Extend the range: =SUM({m.group(1)}{start}:{m.group(1)}{last})",
                    found=c.value, expected=f"=SUM({m.group(1)}{start}:{m.group(1)}{last})", impact=-missed))

        # --- hidden rows and columns (only if they hold something)
        hidden_rows = [r for r, d in ws.row_dimensions.items() if d.hidden]
        if hidden_rows:
            groups, cur = [], [hidden_rows[0]]
            for r in sorted(hidden_rows)[1:]:
                if r == cur[-1] + 1:
                    cur.append(r)
                else:
                    groups.append(cur); cur = [r]
            groups.append(cur)
            for g in groups:
                if any(k[0] in g for k in cells):
                    label = f"{g[0]}" if len(g) == 1 else f"{g[0]}-{g[-1]}"
                    out.append(Finding("hidden_rows_cols", ws.title, f"Rows {label}",
                        f"Row{'s' if len(g) > 1 else ''} {label} {'are' if len(g) > 1 else 'is'} hidden but still "
                        f"{'hold' if len(g) > 1 else 'holds'} data that feeds the sheet.",
                        fix="Unhide and check them, or group them with a clear label if hiding is intended."))
        for key, d in ws.column_dimensions.items():
            if not d.hidden:
                continue
            lo_c, hi_c = d.min or column_index_from_string(key), d.max or column_index_from_string(key)
            for ci in range(lo_c, hi_c + 1):
                if ci in by_col:
                    L = get_column_letter(ci)
                    out.append(Finding("hidden_rows_cols", ws.title, f"Column {L}",
                        f"Column {L} is hidden and holds {len(by_col[ci])} filled cell{'s' if len(by_col[ci]) > 1 else ''}.",
                        fix="Unhide and review it. If it matters to the working, it should be visible."))

        # --- disguised cells
        for (r, cidx), c in cells.items():
            if c.number_format and c.number_format.replace(" ", "") == ";;;":
                out.append(Finding("disguised_cell", ws.title, c.coordinate,
                    f"{c.coordinate} has a value but its number format (;;;) makes it invisible.",
                    fix="Reset the number format so the value shows.", found=str(wv.cell(r, cidx).value)))
                continue
            color = getattr(c.font.color, "rgb", None) if c.font and c.font.color else None
            fill = c.fill.fgColor.rgb if c.fill and c.fill.fill_type == "solid" else "FFFFFFFF"
            if isinstance(color, str) and color.upper().endswith("FFFFFF") and str(fill).upper().endswith("FFFFFF"):
                out.append(Finding("disguised_cell", ws.title, c.coordinate,
                    f"{c.coordinate} holds {inr(wv.cell(r, cidx).value) if num(wv.cell(r, cidx).value) else repr(c.value)} "
                    f"in white font on a white background, so nobody reading the sheet can see it.",
                    fix="Show it in normal font with a label, or remove it.",
                    found=str(c.value), impact=wv.cell(r, cidx).value if num(wv.cell(r, cidx).value) else None))
            elif c.font and c.font.sz and float(c.font.sz) < 4:
                out.append(Finding("disguised_cell", ws.title, c.coordinate,
                    f"{c.coordinate} uses a font size of {c.font.sz}, too small to read.",
                    fix="Use a normal font size."))

        # --- external links in formulas
        for (r, cidx), c in formulas.items():
            if re.search(r"\[[^\]]+\]", c.value):
                out.append(Finding("external_link", ws.title, c.coordinate,
                    f"{c.coordinate} pulls its value from another workbook. If that file moves or changes, "
                    f"this figure goes stale without warning.",
                    fix="Paste the figure as a value with its source noted, or include the linked file.",
                    found=c.value))

        # --- open items
        OPEN = re.compile(r"(\bTBD\b|\bto be (checked|confirmed|verified)\b|\bpending\b|\bcheck\b|\?\?|\bXXX+\b|"
                          r"\bfollow[- ]?up\b|\bconfirm\b|\bquery\b)", re.I)
        for (r, cidx), c in cells.items():
            fill = c.fill.fgColor.rgb if c.fill and c.fill.fill_type == "solid" else None
            if isinstance(c.value, str) and not c.value.startswith("=") and OPEN.search(c.value):
                out.append(Finding("open_item", ws.title, c.coordinate,
                    f"{c.coordinate} still says \"{c.value[:60]}\". Close this point before the file goes for review.",
                    fix="Resolve the point and update or delete the note.", found=c.value))
            elif isinstance(fill, str) and fill.upper().endswith("FFFF00"):
                out.append(Finding("open_item", ws.title, c.coordinate,
                    f"{c.coordinate} is highlighted yellow, which usually marks something still open.",
                    fix="Clear the highlight once the point is resolved."))

        # --- unexplained hardcodes: lone typed numbers outside input columns
        for cidx, colcells in by_col.items():
            nums = [c for c in colcells.values() if num(c.value)]
            if not nums:
                continue
            nonblank = len(colcells)
            if len(nums) / nonblank > 0.5 and len(nums) >= 3:
                continue  # an input column
            for c in nums:
                if c.comment:
                    continue
                right = ws.cell(c.row, c.column + 1).value
                if isinstance(right, str) and re.search(r"source|as per|per |ref|confirmed|invoice|ledger", right, re.I):
                    continue
                if ws.cell(c.row, c.column).row == 1:
                    pass
                out.append(Finding("unexplained_hardcode", ws.title, c.coordinate,
                    f"{c.coordinate} is a typed figure ({c.value}) with no source noted. "
                    f"A reviewer's first question will be \"where is this from?\".",
                    fix="Add a comment or a note next to it saying where the number comes from.",
                    found=str(c.value)))

        # --- working paper header (visible sheets only)
        if ws.sheet_state == "visible":
            top = " ".join(str(ws.cell(r, cc).value) for r in range(1, 9) for cc in range(1, 7)
                           if ws.cell(r, cc).value is not None).lower()
            need = {"client or entity name": r"client|entity|company|name of",
                    "period": r"period|year ended|fy\s?\d|financial year|as at|as on",
                    "W/P reference": r"w/?p|ref(erence)?\b",
                    "prepared by": r"prepared by|preparer",
                    "date": r"\bdate\b"}
            missing = [k for k, pat in need.items() if not re.search(pat, top)]
            if missing:
                out.append(Finding("wp_header", ws.title, "",
                    f"The '{ws.title}' sheet has no {', '.join(missing[:-1]) + ' or ' + missing[-1] if len(missing) > 1 else missing[0]} at the top.",
                    fix="Add a standard header: client, period, W/P reference, prepared by and date."))

        sheets_info.append(info)

    # --- dedupe: one finding per cell, highest priority wins
    best = {}
    for f in out:
        key = (f.sheet, f.cell) if f.cell and f.cell[0].isalpha() and f.cell[1:2] != "o" and not f.cell.startswith(("Rows", "Column")) else (f.sheet, f.cell, f.check)
        if key not in best or PRIORITY.index(f.check) < PRIORITY.index(best[key].check):
            best[key] = f
    findings = sorted(best.values(), key=lambda f: (SEVERITY_ORDER[f.severity], f.sheet, f.check, f.cell))

    res = ScanResult(findings=findings, sheets=sheets_info,
                     stats={"formulas": total_formulas, "cached_missing": cached_missing,
                            "sheets": len(sheets_info)})
    return res


def verdict(findings) -> str:
    sev = {f["severity"] if isinstance(f, dict) else f.severity for f in findings}
    if "high" in sev:
        return "not_ready"
    if sev:
        return "notes"
    return "ready"


VERDICT_LABEL = {"ready": "Ready for review", "notes": "Ready with notes", "not_ready": "Not ready"}
