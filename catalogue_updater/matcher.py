"""Product matching: name similarity first, then pack-size (variant) resolution."""
from __future__ import annotations

from dataclasses import dataclass, field

from rapidfuzz import fuzz

from .normalize import Size, TextNormalizer, parse_size_text, sizes_match, to_size


@dataclass
class CatalogueRow:
    row: int                 # Excel row number
    name: str
    variant: str
    item_code: object
    price: object
    mrp: object
    stock: object
    size: Size | None        # from quantity + unit columns
    alt_size: Size | None    # from variant text, e.g. "950 - 1050 gm"
    category: str

    def label(self) -> str:
        v = (self.variant or "").strip(" -=>")
        size = self.size or self.alt_size
        parts = [self.name.strip()]
        if size:
            parts.append(str(size))
        if v and v != "-":
            parts.append(f"[{v}]")
        return " | ".join(parts) + f" (row {self.row}, item {self.item_code})"


@dataclass
class ProductGroup:
    """All catalogue rows sharing one parent product name."""
    key: str
    name: str
    aliases: list
    extra: list
    rows: list = field(default_factory=list)


@dataclass
class Candidate:
    score: float
    group: ProductGroup


def build_groups(rows: list[CatalogueRow], norm: TextNormalizer) -> list[ProductGroup]:
    groups: dict[str, ProductGroup] = {}
    for r in rows:
        key = " ".join(str(r.name).lower().split())
        g = groups.get(key)
        if g is None:
            aliases, extra = norm.catalogue_profile(r.name)
            if not aliases:
                continue
            g = groups[key] = ProductGroup(key, r.name.strip(), aliases, extra)
        g.rows.append(r)
    return list(groups.values())


class Matcher:
    def __init__(self, groups: list[ProductGroup], cfg: dict):
        self.groups = groups
        m = cfg["matching"]
        self.tok_thr = m["token_similarity_threshold"]
        self.min_fuzzy_len = m["min_token_length_for_fuzzy"]
        self.w_farmer = m["farmer_coverage_weight"]
        self.size_tol = m["size_tolerance"]

    # -- name similarity -------------------------------------------------
    def _tok_sim(self, a: str, b: str) -> float:
        if a == b:
            return 1.0
        if min(len(a), len(b)) < self.min_fuzzy_len:
            return 0.0           # short words must match exactly ("red" != "rod")
        s = fuzz.ratio(a, b) / 100
        return s if s >= self.tok_thr else 0.0

    def _coverage(self, src: list[str], tgt: list[str]) -> float:
        if not src:
            return 0.0
        return sum(max((self._tok_sim(s, t) for t in tgt), default=0.0) for s in src) / len(src)

    def score(self, farmer_tokens: list[str], group: ProductGroup) -> float:
        """Order-independent, spelling-tolerant token overlap.

        farmer coverage: how much of the farmer's name is found in the
        product name (incl. bracketed text); product coverage: how much of the
        product's core name is explained by the farmer's name. Scored per alias
        ('Palak / Spinach' -> 'palak' and 'spinach') and the best alias wins.
        """
        best = 0.0
        for alias in group.aliases:
            fc = self._coverage(farmer_tokens, alias + group.extra)
            pc = self._coverage(alias, farmer_tokens)
            best = max(best, self.w_farmer * fc + (1 - self.w_farmer) * pc)
        return round(best, 4)

    def rank(self, farmer_tokens: list[str], category: str | None = None, top: int = 5) -> list[Candidate]:
        if not farmer_tokens:
            return []
        cat = (category or "").strip().lower()
        scored = [Candidate(self.score(farmer_tokens, g), g) for g in self.groups]
        scored = [c for c in scored if c.score > 0]
        # category agreement is only a tie-breaker, never a reason to match
        scored.sort(key=lambda c: (c.score, any((r.category or "").strip().lower() == cat
                                               for r in c.group.rows)), reverse=True)
        return scored[:top]

    # -- variant resolution ---------------------------------------------
    def resolve_variant(self, group: ProductGroup, want: Size | None):
        """Pick the catalogue row whose pack size equals the farmer's pack size.

        Returns (row | None, note). Exact quantity/unit matches beat matches
        inferred from the variant text (e.g. Papaya sold per piece of '950-1050 gm').
        """
        rows = group.rows
        if want is None:
            if len(rows) == 1:
                return rows[0], "pack size missing in extract; product has a single variant"
            return None, "pack size missing in extract and product has several variants"

        exact = [r for r in rows if sizes_match(want, r.size, self.size_tol)]
        if len(exact) == 1:
            return exact[0], ""
        if len(exact) > 1:
            return None, f"{len(exact)} catalogue rows have pack size {want} (duplicate variants)"

        inferred = [r for r in rows if sizes_match(want, r.alt_size, self.size_tol)]
        if len(inferred) == 1:
            r = inferred[0]
            return r, (f"pack {want} matched via variant description '{str(r.variant).strip()}' "
                       f"(catalogue unit: {r.size or 'n/a'})")
        if len(inferred) > 1:
            return None, f"{len(inferred)} catalogue rows could be pack size {want}"

        avail = "; ".join(f"{r.size or r.alt_size or '?'} (row {r.row})" for r in rows)
        return None, f"pack size {want} not in catalogue. Available: {avail}"


def catalogue_row_sizes(qty, unit, variant) -> tuple[Size | None, Size | None]:
    return to_size(qty, unit), parse_size_text(variant)
