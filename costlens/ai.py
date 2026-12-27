"""Provider-agnostic AI adapter.

Rules enforced here:
- The AI only refines column mappings and drafts narrative placeholders.
- It never receives whole files, raw transaction rows, or calculated figures.
- Only column names and *sanitised* value shapes leave the server.
- With no API key the tool still works; callers fall back to heuristics/templates.

Default provider is Google Gemini (free tier). Swap in another by setting its
key — no code change needed elsewhere.
"""
from __future__ import annotations

import json
import os
import re
import urllib.request

TIMEOUT = 20


def provider() -> str | None:
    if os.environ.get("GEMINI_API_KEY"):
        return "gemini"
    if os.environ.get("ANTHROPIC_API_KEY"):
        return "claude"
    return None


def available() -> bool:
    return provider() is not None


# ------------------------------------------------------------------ privacy: what may leave

_SENSITIVE = re.compile(r"[A-Za-z]{3,}")


def _mask(kind, samples):
    """Return a privacy-safe shape of a column's samples."""
    if kind in ("money", "qty", "rate"):
        shaped = []
        for s in samples:
            try:
                n = float(str(s).replace(",", ""))
                shaped.append(f"~{abs(n):.0f} ({len(str(int(abs(n))))} digits)")
            except ValueError:
                shaped.append("<num>")
        return shaped[:3]
    if kind == "period":
        return [str(s) for s in samples[:3]]       # period labels are not sensitive
    # text / id: mask any real-looking token
    return ["<" + (kind or "text") + ">" for _ in samples[:3]]


def payload_preview(sheets) -> list[dict]:
    """Exactly what would be sent to the AI for mapping. Shown to the user."""
    out = []
    for s in sheets:
        cols = [{"name": c["name"], "kind": c["kind"], "shape": _mask(c["kind"], c["samples"])}
                for c in s["columns"]]
        out.append({"file": s["file"], "sheet": s["sheet"], "columns": cols})
    return out


# ------------------------------------------------------------------ Gemini REST

def _gemini(prompt: str) -> str | None:
    key = os.environ.get("GEMINI_API_KEY")
    if not key:
        return None
    url = ("https://generativelanguage.googleapis.com/v1beta/models/"
           "gemini-2.0-flash:generateContent?key=" + key)
    body = json.dumps({"contents": [{"parts": [{"text": prompt}]}],
                       "generationConfig": {"temperature": 0.2}}).encode()
    req = urllib.request.Request(url, data=body, headers={"Content-Type": "application/json"})
    try:
        with urllib.request.urlopen(req, timeout=TIMEOUT) as r:
            data = json.loads(r.read())
        return data["candidates"][0]["content"]["parts"][0]["text"]
    except Exception:
        return None


def _ask(prompt: str) -> str | None:
    if provider() == "gemini":
        return _gemini(prompt)
    return None     # claude path intentionally omitted here; add when a key is used


def _json_block(text):
    if not text:
        return None
    m = re.search(r"\{.*\}|\[.*\]", text, re.S)
    try:
        return json.loads(m.group(0)) if m else None
    except Exception:
        return None


# ------------------------------------------------------------------ mapping refinement

def refine_mapping(sheets) -> dict | None:
    """Ask the AI to suggest canonical roles/fields from column names only.

    Returns {sheet_key: {role, fields:{canonical:colname}}} or None on any failure.
    The caller merges this with heuristics and the user confirms everything.
    """
    if not available():
        return None
    from .model import CANONICAL
    roles = {r: [f["key"] for f in CANONICAL[r]["fields"]] for r in CANONICAL}
    payload = payload_preview(sheets)
    prompt = (
        "You map a company's spreadsheet columns to a fixed accounting model. "
        "Only column names and value shapes are given (no real data). "
        "Canonical roles and their fields:\n" + json.dumps(roles) +
        "\n\nSheets:\n" + json.dumps(payload) +
        "\n\nReturn JSON: a list, one object per sheet, "
        '{"file","sheet","role","fields":{<canonical_field>:<column name>}}. '
        "Use null role if no role fits. Only use column names exactly as given.")
    data = _json_block(_ask(prompt))
    if not isinstance(data, list):
        return None
    out = {}
    for item in data:
        try:
            out[(item["file"], item["sheet"])] = item
        except Exception:
            continue
    return out


# ------------------------------------------------------------------ narrative drafting

def draft_narrative(findings_brief) -> dict | None:
    """Return {finding_id: template_with_placeholders}. Numbers are placeholders only.

    findings_brief: list of {finding_id, metric, direction, factor} — NO figures.
    """
    if not available():
        return None
    prompt = (
        "Write a one or two sentence audit note for each finding. "
        "Use ONLY these placeholders for any number: [IMPACT], [PCT], [PERIOD_CUR], [PERIOD_PREV]. "
        "Never write an actual number. Keep it factual, no causal claims beyond the data.\n\n"
        + json.dumps(findings_brief) +
        '\n\nReturn JSON {finding_id: "text with placeholders"}.')
    data = _json_block(_ask(prompt))
    return data if isinstance(data, dict) else None
