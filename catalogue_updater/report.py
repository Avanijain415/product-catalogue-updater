"""Write the reconciliation report workbook."""
from __future__ import annotations

from datetime import datetime
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from .normalize import tidy_number
from .updater import IGNORED, INVALID, REVIEW, UNMATCHED, UPDATED, RunResult

HEAD_FILL = PatternFill("solid", fgColor="1F4E78")
HEAD_FONT = Font(bold=True, color="FFFFFF")
SEV_FILL = {"ERROR": "F8CBAD", "WARNING": "FFE699", "INFO": "DDEBF7"}


def _sheet(wb, title, headers, rows, widths=None):
    ws = wb.create_sheet(title)
    ws.append(headers)
    for c in ws[1]:
        c.fill, c.font = HEAD_FILL, HEAD_FONT
        c.alignment = Alignment(wrap_text=True, vertical="center")
    for r in rows:
        ws.append(list(r))
    for i, h in enumerate(headers, 1):
        longest = max([len(str(h))] + [len(str(r[i - 1])) for r in rows if r[i - 1] is not None])
        ws.column_dimensions[get_column_letter(i)].width = (widths or {}).get(h, min(max(10, longest + 2), 70))
    for row in ws.iter_rows(min_row=2):
        for c in row:
            c.alignment = Alignment(wrap_text=True, vertical="top")
    ws.freeze_panes = "A2"
    if rows:
        ws.auto_filter.ref = ws.dimensions
    return ws


def _farmer_cols(o):
    ln = o.line
    return [ln.row, ln.name, ln.category, tidy_number(ln.delivered), ln.unit,
            tidy_number(ln.pack_size), tidy_number(ln.sale), tidy_number(ln.mrp)]


def _cand(c):
    if c is None:
        return ""
    rows = "; ".join(f"row {r.row}: {r.size or r.alt_size or '?'}" for r in c.group.rows[:6])
    return f"{c.group.name.strip()}  [score {c.score:.2f}]  ({rows})"


def write_report(res: RunResult, path) -> Path:
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    wb = Workbook()
    wb.remove(wb.active)
    by = lambda s: [o for o in res.outcomes if o.status == s]  # noqa: E731
    upd, rev, unm, ign, inv = by(UPDATED), by(REVIEW), by(UNMATCHED), by(IGNORED), by(INVALID)
    sev = lambda s: sum(1 for i in res.issues if i.severity == s)  # noqa: E731

    summary = [
        ("Run at", datetime.now().strftime("%Y-%m-%d %H:%M")),
        ("Product file", res.product_file),
        ("Farmer extract", res.farmer_file),
        ("Updated product file", res.output_file or "(dry run - not written)"),
        ("Stock mode", "packs: Delivered / Pack Size added" if res.stock_mode == "packs"
         else "delivered: raw Delivered Qnty added"),
        ("Catalogue products read", res.catalogue_rows),
        ("Farmer extract lines", len(res.outcomes)),
        ("Updated (auto / manual mapping)", len(upd)),
        ("Needs manual review", len(rev)),
        ("Unmatched / additional products", len(unm)),
        ("Ignored via manual mapping", len(ign)),
        ("Invalid lines", len(inv)),
        ("Price/MRP/stock cells written", len(res.changes)),
        ("Issues: errors / warnings / info", f"{sev('ERROR')} / {sev('WARNING')} / {sev('INFO')}"),
        ("Integrity check", res.integrity_msg),
    ]
    ws = _sheet(wb, "Summary", ["Item", "Value"], summary, {"Item": 34, "Value": 90})
    for c in ws["A"]:
        c.font = Font(bold=True, color=c.font.color.rgb if c.row == 1 else "000000")

    fhead = ["Extract row", "Farmer product", "Category", "Delivered", "Unit", "Pack size",
             "Sale price", "MRP"]

    changes = {(c.row, c.field): c for c in res.changes}
    rows = []
    for o in upd:
        t = o.target
        p, m, s = (changes.get((t.row, f)) for f in ("sale_price", "mrp", "stock"))
        rows.append(_farmer_cols(o) + [
            t.row, t.item_code, t.name.strip(), str(t.size or t.alt_size or ""),
            o.method, None if o.score is None else round(o.score, 2),
            t.price, p.new if p else "(unchanged)",
            t.mrp, m.new if m else "(unchanged)",
            t.stock, tidy_number(o.stock_add) if o.stock_add is not None else 0,
            s.new if s else "(unchanged)", o.note])
    _sheet(wb, "Updated", fhead + [
        "Catalogue row", "Item code", "Matched catalogue product", "Matched pack", "Match method",
        "Score", "Old price", "New price", "Old MRP", "New MRP", "Old stock", "Stock added",
        "New stock", "Notes"], rows)

    rows = [_farmer_cols(o) + [o.note] + [_cand(o.candidates[i]) if i < len(o.candidates) else ""
                                           for i in range(3)] for o in rev]
    _sheet(wb, "Manual Review", fhead + ["Reason", "Candidate 1", "Candidate 2", "Candidate 3"], rows,
           {"Reason": 60, "Candidate 1": 60, "Candidate 2": 45, "Candidate 3": 45})

    rows = [_farmer_cols(o) + ["Not in catalogue (new/additional product)",
                               _cand(o.candidates[0]) if o.candidates else ""] for o in unm + ign]
    for r, o in zip(rows, unm + ign):
        if o.status == IGNORED:
            r[-2] = "Ignored via manual_mappings.csv"
    _sheet(wb, "Unmatched Products", fhead + ["Status", "Closest catalogue name (not used)"], rows,
           {"Closest catalogue name (not used)": 60})

    order = {"ERROR": 0, "WARNING": 1, "INFO": 2}
    issues = sorted(res.issues, key=lambda i: (order[i.severity], i.source, i.row or 0))
    ws = _sheet(wb, "Data Issues", ["Severity", "Source", "Row", "Product", "Issue"],
                [(i.severity, i.source, i.row, i.product, i.message) for i in issues],
                {"Product": 45, "Issue": 80})
    for row in ws.iter_rows(min_row=2):
        row[0].fill = PatternFill("solid", fgColor=SEV_FILL[row[0].value])

    wb.save(path)
    return path
