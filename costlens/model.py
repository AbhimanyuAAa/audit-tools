"""Canonical data model and result dataclasses for CostLens.

The canonical model is the small, fixed vocabulary that every uploaded dataset
is mapped onto. Analysis Recipes are written against these canonical field
names, so a recipe never needs to know a company's own column names.
"""
from __future__ import annotations

from dataclasses import dataclass, field, asdict
from typing import Any

# ------------------------------------------------------------------ canonical tables & fields
# Each canonical "table" is a logical role a sheet can play. A field has a key,
# a human label, the kind of value, and whether a recipe can rely on it.

FieldDef = dict  # {key,label,kind,required,hint}


def _f(key, label, kind, required=False, hint=""):
    return {"key": key, "label": label, "kind": kind, "required": required, "hint": hint}


CANONICAL: dict[str, dict] = {
    "purchases": {
        "label": "Purchase register",
        "hint": "Raw material bought in the period — one row per material (or per invoice line).",
        "fields": [
            _f("period", "Period", "period", True, "Which quarter/month the row belongs to"),
            _f("material_id", "Material code", "id", True),
            _f("material_name", "Material name", "text"),
            _f("grade", "Grade", "text", hint="Material grade, if graded"),
            _f("supplier_id", "Supplier", "text"),
            _f("quantity", "Quantity", "qty", True),
            _f("value", "Purchase value", "money", True),
            _f("rate", "Rate", "rate", hint="Per-unit rate; derived from value/quantity if absent"),
        ],
    },
    "issues": {
        "label": "Material issues / consumption",
        "hint": "Raw material actually issued to production.",
        "fields": [
            _f("period", "Period", "period", True),
            _f("material_id", "Material code", "id", True),
            _f("material_name", "Material name", "text"),
            _f("quantity", "Quantity issued", "qty", True),
            _f("value", "Issue value", "money"),
        ],
    },
    "production": {
        "label": "Production register",
        "hint": "Output produced — gross output, rejections, input consumed.",
        "fields": [
            _f("period", "Period", "period", True),
            _f("product_id", "Product code", "id"),
            _f("input_qty", "Input quantity", "qty", hint="Raw input charged, for yield"),
            _f("gross_output", "Gross output", "qty", True),
            _f("rejection_qty", "Rejection quantity", "qty"),
            _f("net_output", "Net output", "qty", hint="Derived gross − rejection if absent"),
        ],
    },
    "sales": {
        "label": "Sales register",
        "hint": "Goods sold — quantity and revenue, returns if available.",
        "fields": [
            _f("period", "Period", "period", True),
            _f("product_id", "Product code", "id"),
            _f("quantity", "Quantity sold", "qty", True),
            _f("revenue", "Revenue", "money", True),
            _f("return_qty", "Return quantity", "qty"),
        ],
    },
    "stock": {
        "label": "Closing stock / inventory",
        "hint": "WIP and finished-goods closing stock, with quantity and value.",
        "fields": [
            _f("period", "Period", "period", True),
            _f("item_type", "Item type", "text", True, "RM, WIP or FG"),
            _f("item_id", "Item code", "id"),
            _f("quantity", "Quantity", "qty", True),
            _f("value", "Value", "money", True),
        ],
    },
    "financials": {
        "label": "Financial summary",
        "hint": "The headline figures: cost of materials consumed, change in inventory, revenue, direct expenses.",
        "fields": [
            _f("period", "Period", "period", True),
            _f("comc", "Cost of materials consumed", "money", True),
            _f("inventory_change", "Change in inventories", "money", True),
            _f("revenue", "Revenue from operations", "money", True),
            _f("direct_expenses", "Direct expenses", "money"),
        ],
    },
}

KINDS = {
    "period": "Reporting period",
    "id": "Identifier / code",
    "text": "Text / category",
    "qty": "Quantity",
    "money": "Monetary value",
    "rate": "Per-unit rate",
}

# Keyword hints used by the heuristic mapper (lower-cased substring → canonical field).
# Deliberately conservative; the AI layer and the user fill the gaps.
HINTS: dict[str, list[tuple[str, str]]] = {
    "purchases": [
        ("period|quarter|month|qtr|date", "period"),
        ("mat.*code|item.*code|material.*id|item.*no|material code|item no|fibre code|.*code", "material_id"),
        ("mat.*name|material.*desc|item.*desc|description|particular|fibre$|fibre ", "material_name"),
        ("grade|count", "grade"),
        ("supplier|vendor|party|mill", "supplier_id"),
        ("qty|quantity|kgs|kg|tonne|tons|units", "quantity"),
        ("value|amount|purchase val|total", "value"),
        ("rate|price per|avg rate|average rate|per kg|per tonne", "rate"),
    ],
    "issues": [
        ("period|quarter|month|qtr", "period"),
        ("mat.*code|item.*code|material.*id|fibre code|.*code", "material_id"),
        ("name|desc|particular", "material_name"),
        ("issue.*qty|consum|qty|quantity|kgs|kg issued|kg", "quantity"),
        ("value|amount", "value"),
    ],
    "production": [
        ("period|quarter|month|qtr", "period"),
        ("product.*code|prod.*id|sku|count", "product_id"),
        ("input|charge|lmt|melt", "input_qty"),
        ("gross|produced|casting|output|production|yarn", "gross_output"),
        ("reject|rework|scrap|waste", "rejection_qty"),
        ("net", "net_output"),
    ],
    "sales": [
        ("period|quarter|month|qtr", "period"),
        ("product.*code|sku", "product_id"),
        ("qty|quantity|tonne|units|kg sold|kg", "quantity"),
        ("revenue|sales value|turnover|amount", "revenue"),
        ("return", "return_qty"),
    ],
    "stock": [
        ("period|quarter|month|qtr", "period"),
        ("type|category|class", "item_type"),
        ("code|item.*id|product", "item_id"),
        ("qty|quantity|kg", "quantity"),
        ("value|amount|closing val", "value"),
    ],
    "financials": [
        ("period|quarter|month|qtr", "period"),
        ("material consum|comc|cost of material|rm consum", "comc"),
        ("change in inv|inventory change|changes in inv|inventory mov|inv movement", "inventory_change"),
        ("revenue|turnover|sales", "revenue"),
        ("direct exp|manufactur|overhead|conversion", "direct_expenses"),
    ],
}


# ------------------------------------------------------------------ result dataclasses

@dataclass
class Calc:
    """A single registered calculation. Every number shown traces back to one."""
    calc_id: str
    recipe_id: str
    label: str
    formula: str
    inputs: list[dict]          # [{name, value, source}]
    value: float
    unit: str = "INR"
    reconciliation: str = "reconciled"   # reconciled | partial | unreconciled

    def dict(self):
        return asdict(self)


@dataclass
class Finding:
    finding_id: str
    metric_id: str
    title: str
    direction: str              # increase | decrease | neutral
    impact: float               # rupee impact on the consumption numerator
    confidence: str             # high | medium | low
    label: str                  # uncertainty label (see LABELS)
    evidence: list[str]         # calc_ids
    materiality: str = ""       # high | moderate | low | ""
    narrative: str = ""
    hypotheses: list[dict] = field(default_factory=list)
    challenges: list[dict] = field(default_factory=list)

    def dict(self):
        return asdict(self)


@dataclass
class Capability:
    recipe_id: str
    label: str
    status: str                 # available | partial | unavailable
    reason: str
    missing: list[str] = field(default_factory=list)
    recommend: str = ""

    def dict(self):
        return asdict(self)


# Uncertainty labels — shown on every finding so nothing looks more certain than it is.
LABELS = {
    "calculated": "Calculated & reconciled",
    "unusual": "Statistically unusual",
    "correlated": "Correlated with movement",
    "hypothesis": "Hypothesis — needs investigation",
    "unsupported": "Unsupported — data missing",
}
