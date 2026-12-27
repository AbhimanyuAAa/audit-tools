"""Data DNA — profile uploaded sheets and propose canonical mappings.

Profiling and mapping suggestions are heuristic (pure Python). The AI layer in
ai.py can refine the suggestions, but this module always produces a usable
result on its own so the tool works with no API key.
"""
from __future__ import annotations

import io
import re
from datetime import datetime, date

import openpyxl

from .model import CANONICAL, HINTS


def _val_kind(values):
    """Classify a column from a sample of its non-empty values."""
    vals = [v for v in values if v not in (None, "")]
    if not vals:
        return "text", ""
    nums = [v for v in vals if isinstance(v, (int, float)) and not isinstance(v, bool)]
    dates = [v for v in vals if isinstance(v, (datetime, date))]
    if dates and len(dates) >= len(vals) * 0.6:
        return "period", ""
    if nums and len(nums) >= len(vals) * 0.8:
        # distinguish money (large, 2dp) from qty / rate roughly
        avg = sum(abs(n) for n in nums) / len(nums)
        unit = ""
        if avg > 100000:
            return "money", unit
        if all(float(n).is_integer() for n in nums) and avg < 100000:
            return "qty", unit
        return "qty", unit
    return "text", ""


def _detect_unit(name, values):
    n = name.lower()
    for u in ("tonne", "tons", "mt", "kgs", "kg", "litre", "ltr", "units", "nos", "hrs", "hours"):
        if u in n:
            return u
    return ""


def profile_workbook(data: bytes, filename: str) -> list[dict]:
    """Return one profile dict per sheet with enough data to map and analyse."""
    wb = openpyxl.load_workbook(io.BytesIO(data), data_only=True, read_only=True)
    sheets = []
    for ws in wb.worksheets:
        rows = []
        for r in ws.iter_rows(values_only=True):
            if any(c not in (None, "") for c in r):
                rows.append(list(r))
            if len(rows) >= 400:
                break
        if not rows:
            continue
        header_idx, header = _find_header(rows)
        body = rows[header_idx + 1:]
        cols = []
        for ci, h in enumerate(header):
            if h is None or str(h).strip() == "":
                continue
            sample = [row[ci] if ci < len(row) else None for row in body]
            kind, _ = _val_kind(sample)
            nonempty = [v for v in sample if v not in (None, "")]
            uniq = len(set(str(v) for v in nonempty))
            cols.append({
                "index": ci,
                "name": str(h).strip(),
                "kind": kind,
                "unit": _detect_unit(str(h), sample),
                "filled": len(nonempty),
                "unique": uniq,
                "samples": [str(v) for v in nonempty[:4]],
            })
        sheets.append({
            "file": filename,
            "sheet": ws.title,
            "rows": len(body),
            "header_row": header_idx,
            "columns": cols,
            "role": None,          # canonical table, filled by suggestion
            "role_conf": 0,
            "map": {},             # canonical field -> column index
        })
    wb.close()
    return sheets


def _find_header(rows):
    """Pick the most likely header row: the early row with the most text cells."""
    best_i, best_score = 0, -1
    for i, r in enumerate(rows[:12]):
        text = sum(1 for c in r if isinstance(c, str) and c.strip())
        nums = sum(1 for c in r if isinstance(c, (int, float)) and not isinstance(c, bool))
        score = text - nums
        if score > best_score and text >= 2:
            best_i, best_score = i, score
    return best_i, rows[best_i]


def _match(colname, patterns):
    n = colname.lower().strip()
    for pat, target in patterns:
        if re.search(pat, n):
            return target
    return None


def suggest_mapping(sheet: dict) -> dict:
    """Heuristically guess the canonical role and field map for one sheet.

    Returns the sheet with role/role_conf/map and a per-field confidence dict.
    """
    scores = {}
    maps = {}
    colnames = {c["index"]: c["name"] for c in sheet["columns"]}
    for role, patterns in HINTS.items():
        fieldmap = {}
        for ci, name in colnames.items():
            target = _match(name, patterns)
            if target and target not in fieldmap:
                fieldmap[target] = ci
        req = [f["key"] for f in CANONICAL[role]["fields"] if f["required"]]
        got_req = sum(1 for k in req if k in fieldmap)
        # required-field coverage dominates; total fields only breaks ties
        scores[role] = (got_req / max(len(req), 1)) * 100 + len(fieldmap)
        maps[role] = (fieldmap, got_req, len(req))
    role = max(scores, key=scores.get) if scores else None
    fieldmap, got_req, n_req = maps.get(role, ({}, 0, 1))
    conf = int(100 * got_req / max(n_req, 1)) if role else 0
    if scores.get(role, 0) < 2:
        role, fieldmap, conf = None, {}, 0
    sheet["role"] = role
    sheet["role_conf"] = conf
    sheet["map"] = fieldmap
    # per-field confidence: present=high, else none
    sheet["field_conf"] = {k: ("suggested" if k in fieldmap else "") for k in
                           ([f["key"] for f in CANONICAL[role]["fields"]] if role else [])}
    return sheet
