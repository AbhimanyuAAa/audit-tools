"""Optional AI layer: rewrites findings as a senior's review comments.

If ANTHROPIC_API_KEY is not set, or the call fails for any reason, the
template messages from the engine are used unchanged. Only the structure of
each finding (sheet, cell, formulas, amounts) is sent, never the workbook.
"""
import json
import logging
import os

log = logging.getLogger(__name__)

MODEL = "claude-opus-5-5"

SYSTEM = (
    "You are a supportive audit senior at an Indian CA firm, reviewing an article assistant's Excel "
    "working paper before it goes to the reviewer. For each finding you receive, write one short review "
    "comment (at most 2 sentences, under 45 words) in plain English, addressed to the preparer as 'you'. "
    "Say what is wrong, why it matters, and the rupee impact if one is given (Indian number format, ₹). "
    "Do not invent numbers or facts that are not in the finding. "
    "Return only a JSON object mapping each finding id to its comment."
)


def explain(findings: list[dict]) -> dict[str, str]:
    """Return {finding_id: comment}. Empty dict means 'use the templates'."""
    if not os.environ.get("ANTHROPIC_API_KEY") or not findings:
        return {}
    try:
        import anthropic
        client = anthropic.Anthropic()
        payload = [{"id": str(i), "check": f["title"], "sheet": f["sheet"], "cell": f["cell"],
                    "found": f["found"], "expected": f["expected"], "impact_inr": f["impact"],
                    "draft": f["message"]} for i, f in enumerate(findings)]
        resp = client.beta.messages.create(
            model=MODEL,
            max_tokens=16000,
            betas=["server-side-fallback-2026-07-01"],
            fallbacks="default",
            output_config={"effort": "low"},
            system=SYSTEM,
            messages=[{"role": "user", "content": json.dumps(payload, ensure_ascii=False)}],
        )
        if resp.stop_reason != "end_turn":
            return {}
        text = "".join(b.text for b in resp.content if b.type == "text").strip()
        text = text[text.find("{"): text.rfind("}") + 1]
        data = json.loads(text)
        return {k: str(v) for k, v in data.items() if isinstance(v, str)}
    except Exception as e:  # never let the AI layer break a scan
        log.warning("AI explanations skipped: %s", e)
        return {}
