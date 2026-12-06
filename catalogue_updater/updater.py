"""End-to-end pipeline: read -> match -> validate -> apply -> verify."""
from __future__ import annotations

import csv
import json
import logging
import math
from dataclasses import dataclass, field
from pathlib import Path

from .io_excel import InputError, load_workbook_any, locate_columns
from .matcher import Candidate, CatalogueRow, Matcher, build_groups, catalogue_row_sizes
from .normalize import TextNormalizer, parse_number, tidy_number, to_size

log = logging.getLogger("catalogue_updater")

UPDATED, REVIEW, UNMATCHED, IGNORED, INVALID = "UPDATED", "REVIEW", "UNMATCHED", "IGNORED", "INVALID"


# --------------------------------------------------------------------------- data

@dataclass
class Issue:
    severity: str        # ERROR / WARNING / INFO
    source: str          # Farmer extract / Catalogue
    row: int | None
    product: str
    message: str


@dataclass
class FarmerLine:
    row: int
    name: str
    category: str
    ordered: float | None
    delivered: float | None
    unit: str
    cost: float | None
    pack_size: float | None
    sale: float | None
    mrp: float | None
    bad_fields: set = field(default_factory=set)


@dataclass
class Outcome:
    line: FarmerLine
    status: str
    target: CatalogueRow | None = None
    score: float | None = None
    method: str = ""
    note: str = ""
    candidates: list = field(default_factory=list)
    stock_add: float | None = None
    new_price: float | None = None
    new_mrp: float | None = None


@dataclass
class CellChange:
    row: int
    field: str
    old: object
    new: object


@dataclass
class RunResult:
    outcomes: list
    issues: list
    changes: list
    catalogue_rows: int
    product_file: str
    farmer_file: str
    output_file: str | None
    integrity_ok: bool | None
    integrity_msg: str
    stock_mode: str


def load_config(path) -> dict:
    with open(path, encoding="utf-8") as fh:
        return json.load(fh)


# --------------------------------------------------------------------------- readers

def _cell(ws, r, cols, f):
    c = cols.get(f)
    return ws.cell(r, c).value if c else None


def _num(value, issues, src, row, product, fld, bad: set | None = None):
    try:
        return parse_number(value)
    except ValueError:
        issues.append(Issue("ERROR", src, row, product, f"{fld}: '{value}' is not a number"))
        if bad is not None:
            bad.add(fld)
        return None


def read_catalogue(ws, layout, issues) -> list[CatalogueRow]:
    cols, rows, seen_codes = layout.cols, [], {}
    for r in range(layout.header_row + 1, ws.max_row + 1):
        name = _cell(ws, r, cols, "name")
        if name is None or not str(name).strip():
            if any(c.value not in (None, "") for c in ws[r]):
                issues.append(Issue("INFO", "Catalogue", r, "", "row has no product name; ignored for matching"))
            continue
        name = str(name)
        variant = _cell(ws, r, cols, "variant")
        qty, unit = _cell(ws, r, cols, "pack_qty"), _cell(ws, r, cols, "unit")
        size, alt = catalogue_row_sizes(qty, unit, variant)
        row = CatalogueRow(r, name, "" if variant is None else str(variant),
                           _cell(ws, r, cols, "item_code"),
                           _cell(ws, r, cols, "sale_price"), _cell(ws, r, cols, "mrp"),
                           _cell(ws, r, cols, "stock"), size, alt,
                           str(_cell(ws, r, cols, "category") or ""))
        rows.append(row)

        # audit existing data (reported, never changed)
        try:
            p, m = parse_number(row.price), parse_number(row.mrp)
            if p is not None and m is not None and p > m:
                issues.append(Issue("INFO", "Catalogue", r, name, f"existing price {p:g} > MRP {m:g}"))
        except ValueError:
            issues.append(Issue("INFO", "Catalogue", r, name, "existing price/MRP is not numeric"))
        if unit is not None and size is None and "pack_qty" in cols:
            issues.append(Issue("INFO", "Catalogue", r, name, f"unrecognised quantity/unit '{qty} {unit}'"))
        code = row.item_code
        if code not in (None, ""):
            if str(code) in seen_codes:
                issues.append(Issue("INFO", "Catalogue", r, name,
                                    f"item_code {code} also used on row {seen_codes[str(code)]}"))
            else:
                seen_codes[str(code)] = r
    return rows


def read_farmer(ws, layout, issues) -> list[FarmerLine]:
    cols, lines = layout.cols, []
    src = "Farmer extract"
    for r in range(layout.header_row + 1, ws.max_row + 1):
        values = [c.value for c in ws[r]]
        if all(v in (None, "") for v in values):
            continue
        name = str(_cell(ws, r, cols, "name") or "").strip()
        bad: set = set()
        num = lambda f: _num(_cell(ws, r, cols, f), issues, src, r, name, f, bad)  # noqa: E731
        lines.append(FarmerLine(
            row=r, name=name, category=str(_cell(ws, r, cols, "category") or "").strip(),
            ordered=num("ordered"), delivered=num("delivered"),
            unit=str(_cell(ws, r, cols, "unit") or "").strip(),
            cost=num("cost_price"), pack_size=num("pack_size"),
            sale=num("sale_price"), mrp=num("mrp"), bad_fields=bad))
    return lines


def read_manual_mappings(path) -> dict:
    """farmer product name (lower-case) -> ('MAP', item_code) | ('IGNORE', None)."""
    out = {}
    p = Path(path) if path else None
    if not p or not p.exists():
        return out
    with open(p, encoding="utf-8-sig", newline="") as fh:
        lines = [ln for ln in fh if ln.strip() and not ln.lstrip().startswith("#")]
    for rec in csv.DictReader(lines):
        name = (rec.get("farmer_product_name") or "").strip().lower()
        action = (rec.get("action") or "MAP").strip().upper()
        if name:
            out[name] = (action, (rec.get("item_code") or "").strip())
    return out


# --------------------------------------------------------------------------- matching

def match_line(line, matcher, norm, cfg, manual, by_code) -> Outcome:
    m = cfg["matching"]
    if not line.name:
        return Outcome(line, INVALID, note="product name is blank")

    tokens, hint = norm.farmer_profile(line.name)
    want = to_size(line.pack_size, line.unit) if line.pack_size else None
    if want is None and hint is not None:
        want = hint

    # 1) reviewer decisions from manual_mappings.csv take priority
    decision = manual.get(line.name.lower())
    if decision:
        action, code = decision
        if action == "IGNORE":
            return Outcome(line, IGNORED, method="manual mapping", note="ignored via manual_mappings.csv")
        hits = by_code.get(code, [])
        if len(hits) == 1:
            return Outcome(line, UPDATED, hits[0], 1.0, "manual mapping", f"mapped to item {code}")
        return Outcome(line, REVIEW, method="manual mapping",
                       note=f"manual mapping item_code '{code}' matches {len(hits)} catalogue rows")

    # 2) fuzzy name match
    cands: list[Candidate] = matcher.rank(tokens, line.category)
    if not cands or cands[0].score < m["review_threshold"]:
        return Outcome(line, UNMATCHED, score=cands[0].score if cands else 0.0,
                       note="no catalogue product with a similar name", candidates=cands[:3])
    best = cands[0]
    if best.score < m["auto_match_threshold"]:
        return Outcome(line, REVIEW, score=best.score, method="name similarity",
                       note=f"low-confidence name match (score {best.score:.2f})", candidates=cands[:3])
    rivals = [c for c in cands[1:] if c.score >= m["auto_match_threshold"]
              and best.score - c.score < m["ambiguity_margin"]]
    if rivals:
        return Outcome(line, REVIEW, score=best.score, method="name similarity",
                       note="ambiguous: several products match equally well", candidates=cands[:3])

    # 3) pick the variant (pack size) within the matched product
    row, note = matcher.resolve_variant(best.group, want)
    if row is None:
        return Outcome(line, REVIEW, score=best.score, method="name similarity",
                       note=f"product '{best.group.name}' found but {note}", candidates=[best])
    return Outcome(line, UPDATED, row, best.score, "name similarity", note, candidates=cands[:3])


# --------------------------------------------------------------------------- validation

def plan_values(o: Outcome, cfg, issues):
    """Decide the new price / MRP / stock increment for a matched line."""
    ln, tgt, src = o.line, o.target, "Farmer extract"
    warn = lambda sev, msg: issues.append(Issue(sev, src, ln.row, ln.name, msg))  # noqa: E731

    # prices
    sale, mrp = ln.sale, ln.mrp
    for fld, val in (("sale_price", sale), ("mrp", mrp)):
        if val is None and fld not in ln.bad_fields:
            warn("WARNING", f"{fld} missing; existing catalogue value kept")
        elif val is not None and val <= 0:
            warn("ERROR", f"{fld} {val:g} is not positive; existing catalogue value kept")
    sale = sale if sale is not None and sale > 0 else None
    mrp = mrp if mrp is not None and mrp > 0 else None
    eff_mrp = mrp if mrp is not None else _safe(tgt.mrp)
    eff_sale = sale if sale is not None else _safe(tgt.price)
    if eff_sale is not None and eff_mrp is not None and eff_sale > eff_mrp:
        warn("ERROR", f"sale price {eff_sale:g} > MRP {eff_mrp:g}; prices NOT updated")
        sale = mrp = None
    if sale is not None and ln.cost is not None:
        # cost is per Unit (e.g. per kg); sale price is per pack
        pack_cost = ln.cost * (ln.pack_size or 1)
        if pack_cost > sale:
            warn("WARNING", f"cost per pack {pack_cost:g} > sale price {sale:g} (selling at a loss?)")
    lim = cfg["validation"]["max_price_change_pct"]
    for label, new, old in (("sale price", sale, _safe(tgt.price)), ("MRP", mrp, _safe(tgt.mrp))):
        if new is not None and old:
            pct = (new - old) / old * 100
            if abs(pct) > lim:
                warn("WARNING", f"{label} changes {old:g} -> {new:g} ({pct:+.0f}%); please verify")
    o.new_price, o.new_mrp = sale, mrp

    # stock
    d = ln.delivered
    if ln.ordered is not None and d is not None and d > ln.ordered:
        warn("WARNING", f"delivered {d:g} > ordered {ln.ordered:g}")
    if d is None:
        if "delivered" not in ln.bad_fields:
            warn("WARNING", "delivered quantity missing; stock unchanged")
        return
    if d < 0:
        warn("ERROR", f"delivered quantity {d:g} is negative; stock unchanged")
        return
    if cfg["stock"]["mode"] == "packs" and ln.pack_size:
        packs = d / ln.pack_size
        if abs(packs - round(packs)) > 1e-6:
            warn("WARNING", f"{d:g} {ln.unit} / pack {ln.pack_size:g} = {packs:.2f} packs; "
                            f"{math.floor(packs)} whole packs added")
            packs = math.floor(packs)
        o.stock_add = round(packs)
        if ln.pack_size != 1:
            conv = f"{d:g} {ln.unit} / {ln.pack_size:g} {ln.unit} pack = {o.stock_add} packs"
            o.note = f"{o.note}; {conv}" if o.note else conv
    else:
        if cfg["stock"]["mode"] == "packs":
            warn("WARNING", "pack size missing; delivered quantity added as-is")
        o.stock_add = d


def _safe(v):
    try:
        return parse_number(v)
    except ValueError:
        return None


# --------------------------------------------------------------------------- main

def run(product_path, farmer_path, out_dir, config_path, mappings_path=None,
        dry_run=False, stock_mode=None) -> RunResult:
    cfg = load_config(config_path)
    if stock_mode:
        cfg["stock"]["mode"] = stock_mode
    issues: list[Issue] = []
    norm = TextNormalizer(cfg)

    # read catalogue twice: values for reading, full workbook for writing
    wb_vals, _ = load_workbook_any(product_path, data_only=True)
    wb_out, fmt = load_workbook_any(product_path, data_only=False)
    layout = locate_columns(wb_vals, cfg["columns"]["product"], cfg["columns"]["required"]["product"])
    ws_vals, ws_out = wb_vals[layout.sheet_name], wb_out[layout.sheet_name]
    cat_rows = read_catalogue(ws_vals, layout, issues)
    log.info("Catalogue: %d products on sheet '%s'", len(cat_rows), layout.sheet_name)
    if fmt == "xls":
        issues.append(Issue("INFO", "Catalogue", None, "",
                            "legacy .xls input: values preserved, cell formatting is not"))

    wb_f, _ = load_workbook_any(farmer_path, data_only=True)
    f_layout = locate_columns(wb_f, cfg["columns"]["farmer"], cfg["columns"]["required"]["farmer"])
    lines = read_farmer(wb_f[f_layout.sheet_name], f_layout, issues)
    log.info("Farmer extract: %d lines on sheet '%s'", len(lines), f_layout.sheet_name)
    if not lines:
        raise InputError("Farmer extract has no data rows")

    by_code: dict[str, list] = {}
    for r in cat_rows:
        if r.item_code not in (None, ""):
            by_code.setdefault(str(r.item_code).strip(), []).append(r)
    manual = read_manual_mappings(mappings_path)
    matcher = Matcher(build_groups(cat_rows, norm), cfg)

    outcomes = [match_line(ln, matcher, norm, cfg, manual, by_code) for ln in lines]
    for o in outcomes:
        if o.status == UPDATED:
            plan_values(o, cfg, issues)
        elif o.status == INVALID:
            issues.append(Issue("ERROR", "Farmer extract", o.line.row, o.line.name, o.note))

    # merge lines that hit the same catalogue row (e.g. two deliveries of Palak)
    per_row: dict[int, list[Outcome]] = {}
    for o in outcomes:
        if o.status == UPDATED:
            per_row.setdefault(o.target.row, []).append(o)

    cols = layout.cols
    changes: list[CellChange] = []
    for r, group in per_row.items():
        tgt = group[0].target
        if len(group) > 1:
            issues.append(Issue("WARNING", "Farmer extract", None, tgt.name,
                                f"{len(group)} extract lines map to catalogue row {r}: stock summed, "
                                f"prices from the last line (row {group[-1].line.row})"))
        price = next((o.new_price for o in reversed(group) if o.new_price is not None), None)
        mrp = next((o.new_mrp for o in reversed(group) if o.new_mrp is not None), None)
        adds = [o.stock_add for o in group if o.stock_add is not None]
        if price is not None:
            changes.append(CellChange(r, "sale_price", tgt.price, tidy_number(price)))
        if mrp is not None:
            changes.append(CellChange(r, "mrp", tgt.mrp, tidy_number(mrp)))
        if adds:
            try:
                old = parse_number(tgt.stock)
            except ValueError:
                old = "bad"
            if old == "bad":
                issues.append(Issue("ERROR", "Catalogue", r, tgt.name,
                                    f"existing stock '{tgt.stock}' is not a number; stock NOT updated"))
            else:
                if old is None:
                    issues.append(Issue("WARNING", "Catalogue", r, tgt.name, "existing stock blank; treated as 0"))
                changes.append(CellChange(r, "stock", tgt.stock, tidy_number((old or 0) + sum(adds))))

    out_file, ok, msg = None, None, "dry run: nothing written"
    if not dry_run:
        out_dir = Path(out_dir)
        out_dir.mkdir(parents=True, exist_ok=True)
        out_file = out_dir / f"{Path(product_path).stem} - Updated.xlsx"
        for ch in changes:
            ws_out.cell(ch.row, cols[ch.field]).value = ch.new
        wb_out.save(out_file)
        ok, msg = verify_output(product_path, out_file, layout, changes)
        log.info("Integrity check: %s", msg)

    return RunResult(outcomes, issues, changes, len(cat_rows), str(product_path), str(farmer_path),
                     str(out_file) if out_file else None, ok, msg, cfg["stock"]["mode"])


def verify_output(src_path, out_path, layout, changes) -> tuple[bool, str]:
    """Re-open both files and prove that only the planned cells changed."""
    a, _ = load_workbook_any(src_path)
    b, _ = load_workbook_any(out_path)
    allowed = {(c.row, layout.cols[c.field]): c.new for c in changes}
    if a.sheetnames != b.sheetnames:
        return False, f"sheet list changed: {a.sheetnames} -> {b.sheetnames}"
    unexpected, checked = [], 0
    for name in a.sheetnames:
        wa, wb_ = a[name], b[name]
        rows, ncols = max(wa.max_row, wb_.max_row), max(wa.max_column, wb_.max_column)
        for r in range(1, rows + 1):
            for c in range(1, ncols + 1):
                checked += 1
                va, vb = wa.cell(r, c).value, wb_.cell(r, c).value
                if name == layout.sheet_name and (r, c) in allowed:
                    if vb != allowed[(r, c)]:
                        unexpected.append(f"{name}!R{r}C{c}: expected {allowed[(r, c)]}, got {vb}")
                elif va != vb:
                    unexpected.append(f"{name}!R{r}C{c}: {va!r} -> {vb!r}")
    if unexpected:
        return False, f"{len(unexpected)} unexpected differences, e.g. {unexpected[:3]}"
    return True, (f"OK: {checked:,} cells compared; nothing changed outside the "
                  f"{len(changes)} price/MRP/stock cells written")
