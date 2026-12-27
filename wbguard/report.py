"""Excel outputs: a findings report and a highlighted copy of the workbook."""
import io
import re

from openpyxl import Workbook, load_workbook
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Font, PatternFill

FILL = {"high": "F8C9C9", "medium": "FBE3B5", "low": "FFF6C8"}
NAVY = "0B2A4A"

# Spreadsheet formula-injection guard: a string pulled from an uploaded file
# (e.g. a cell's found value, a sheet name) could start with =, +, -, @ and be
# re-interpreted as a live formula when the generated report is opened. Forcing
# the cell to a string type keeps it literal text without altering the display.
_RISKY = "=+-@\t\r"


def _defuse_row(ws, row_idx):
    for c in ws[row_idx]:
        if isinstance(c.value, str) and c.value[:1] in _RISKY:
            c.data_type = "s"


def findings_report(scan, findings) -> bytes:
    wb = Workbook()
    ws = wb.active
    ws.title = "Findings"
    ws["A1"] = f"WorkbookGuard self-review: {scan.filename}"
    ws["A1"].font = Font(bold=True, size=14, color=NAVY)
    ws["A2"] = f"Scanned {scan.created_at:%d %b %Y, %H:%M} · Verdict: {scan.verdict_label} · {len(findings)} findings"
    head = ["#", "Severity", "Check", "Sheet", "Cell", "Comment", "Found", "Expected / fix", "Impact (₹)", "Marked OK"]
    for i, h in enumerate(head, 1):
        c = ws.cell(4, i, h)
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor=NAVY)
    for n, f in enumerate(findings, 1):
        row = [n, f.severity.title(), f.title, f.sheet, f.cell, f.message, f.found, f.expected or f.fix,
               f.impact, "Yes" if f.dismissed else ""]
        ws.append(row)
        _defuse_row(ws, ws.max_row)
        ws.cell(ws.max_row, 2).fill = PatternFill("solid", fgColor=FILL[f.severity])
        ws.cell(ws.max_row, 9).number_format = "#,##,##0;-#,##,##0"
    for col, w in zip("ABCDEFGHIJ", [5, 10, 22, 22, 12, 70, 34, 40, 14, 11]):
        ws.column_dimensions[col].width = w
    for row in ws.iter_rows(min_row=5):
        for c in row:
            c.alignment = Alignment(wrap_text=True, vertical="top")
    ws.freeze_panes = "A5"
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def highlighted_copy(data: bytes, filename: str, findings) -> bytes:
    wb = load_workbook(io.BytesIO(data), keep_vba=filename.lower().endswith(".xlsm"))
    for f in findings:
        if f.dismissed or not f.cell or not re.fullmatch(r"[A-Z]{1,3}\d+", f.cell):
            continue
        try:
            c = wb[f.sheet][f.cell]
        except KeyError:
            continue
        c.fill = PatternFill("solid", fgColor=FILL[f.severity])
        c.comment = Comment(f"WorkbookGuard ({f.severity}): {f.message}\nFix: {f.fix}", "WorkbookGuard",
                            width=320, height=140)
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()
