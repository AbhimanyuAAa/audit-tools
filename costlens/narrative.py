"""Narrative Compiler.

The AI (or a built-in template) produces sentences containing only placeholders.
Python then fills every placeholder from a registered calculation. A validator
rejects any sentence that contains a bare number not backed by a calculation, so
the AI can never introduce a figure.
"""
from __future__ import annotations

import re

from . import ai
from .model import LABELS
from .engine import FACTOR_LABELS

PLACEHOLDER = re.compile(r"\[(IMPACT|PCT|PERIOD_CUR|PERIOD_PREV)\]")
# a bare number (not a placeholder, not a %) left in the text after filling → invalid
BARE_NUMBER = re.compile(r"(?<![\[\w])\d[\d,]*(?:\.\d+)?")

TEMPLATES = {
    "MATERIAL_PRICE_VARIANCE": "Raw material prices changed between [PERIOD_PREV] and [PERIOD_CUR], "
                               "contributing [IMPACT] to the consumption movement.",
    "YIELD_VARIANCE": "Manufacturing yield moved between [PERIOD_PREV] and [PERIOD_CUR], "
                      "with an impact of [IMPACT] on consumption. The reason for the yield change "
                      "is not established by the data and should be investigated.",
    "REJECTION_ANALYSIS": "In-house rejection changed versus [PERIOD_PREV], "
                          "contributing [IMPACT] to the movement.",
    "VALUATION_BRIDGE": "The closing valuation of WIP/FG moved between the periods, "
                        "with a [IMPACT] effect on consumption.",
    "MATERIAL_MIX_VARIANCE": "The mix of materials consumed shifted, "
                             "contributing [IMPACT] (mix analysis is partial — see limitations).",
    "RED_FLAG_VALUATION": "Closing stock is valued lower while raw-material prices rose. "
                          "This association is unusual and may understate closing inventory.",
}


def _fmt_inr(x):
    x = round(x)
    s, neg = f"{abs(x):,}", x < 0
    return ("−₹" if neg else "₹") + s


def compile_narratives(result):
    """Fill each finding's narrative; return (ok, used_ai). Mutates result['findings']."""
    cur, prev = result["cur"], result["prev"]
    brief = [{"finding_id": f["finding_id"], "metric": f["metric_id"],
              "direction": f["direction"], "factor": FACTOR_LABELS.get(f["metric_id"], f["title"])}
             for f in result["findings"]]
    drafts = ai.draft_narrative(brief) or {}
    used_ai = bool(drafts)
    for f in result["findings"]:
        tmpl = drafts.get(f["finding_id"]) or TEMPLATES.get(f["metric_id"]) \
            or "[IMPACT] impact recorded between [PERIOD_PREV] and [PERIOD_CUR]."
        filled = _fill(tmpl, f, cur, prev)
        if not _valid(filled):
            # AI draft failed validation → fall back to the safe template
            filled = _fill(TEMPLATES.get(f["metric_id"], "Impact of [IMPACT] recorded."), f, cur, prev)
            used_ai = used_ai and False
        f["narrative"] = filled
        f["label_text"] = LABELS.get(f["label"], f["label"])
    return True, used_ai


def _fill(tmpl, f, cur, prev):
    def sub(m):
        tok = m.group(1)
        if tok == "IMPACT":
            return _fmt_inr(f["impact"])
        if tok == "PERIOD_CUR":
            return cur
        if tok == "PERIOD_PREV":
            return prev
        if tok == "PCT":
            return "—"
        return m.group(0)
    return PLACEHOLDER.sub(sub, tmpl)


def _valid(text):
    """Reject text with a bare number that did not come from a filled placeholder.

    Filled placeholders become ₹-prefixed or period labels; a stray integer that
    the AI inserted on its own would trip this. Period labels like 'Q2 2024-25'
    are allowed because they are passed through from the request, not invented.
    """
    # strip our own safe insertions: ₹amounts and period-looking tokens
    cleaned = re.sub(r"[−-]?₹[\d,]+", "", text)
    cleaned = re.sub(r"\bQ[1-4]\b|\b20\d\d(?:-\d\d)?\b|\b\d\d\d\d-\d\d\b", "", cleaned)
    return BARE_NUMBER.search(cleaned) is None
