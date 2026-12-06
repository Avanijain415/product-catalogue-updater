"""Text, number and pack-size normalisation."""
from __future__ import annotations

import re
from dataclasses import dataclass

# --------------------------------------------------------------------------- numbers

_NUM_CLEAN = re.compile(r"(?i)(rs\.?|inr|₹|,|\s)")


def parse_number(value) -> float | None:
    """Return a float, None for blank, or raise ValueError for unparseable text.

    Accepts ints/floats and text such as "₹ 1,250.50" or "Rs 45".
    """
    if value is None or isinstance(value, bool):
        return None
    if isinstance(value, (int, float)):
        return float(value)
    text = _NUM_CLEAN.sub("", str(value))
    if text in ("", "-", "na", "NA", "n/a", "N/A"):
        return None
    return float(text)  # raises ValueError on garbage


def tidy_number(x: float | None):
    """Store whole numbers as int so Excel cells keep their original look."""
    if x is None:
        return None
    x = round(float(x), 4)
    return int(x) if x.is_integer() else x


# --------------------------------------------------------------------------- units / sizes

UNIT_ALIASES = {
    "g": "gm", "gm": "gm", "gms": "gm", "gr": "gm", "gram": "gm", "grams": "gm", "gramme": "gm",
    "kg": "kg", "kgs": "kg", "kilo": "kg", "kilos": "kg", "kilogram": "kg", "kilograms": "kg",
    "ml": "ml", "l": "ltr", "lt": "ltr", "ltr": "ltr", "ltrs": "ltr",
    "litre": "ltr", "liter": "ltr", "litres": "ltr", "liters": "ltr",
    "pc": "piece", "pcs": "piece", "piece": "piece", "pieces": "piece", "nos": "piece",
    "no": "piece", "each": "piece", "unit": "piece", "units": "piece",
    "bundle": "bundle", "bundles": "bundle", "bunch": "bundle", "bunches": "bundle",
    "punnet": "punnet", "punnets": "punnet",
    "pack": "pack", "packet": "pack", "packs": "pack",
}

# canonical unit -> (dimension, factor to base unit)
UNIT_BASE = {
    "gm": ("mass", 1.0), "kg": ("mass", 1000.0),
    "ml": ("volume", 1.0), "ltr": ("volume", 1000.0),
    "piece": ("count", 1.0), "bundle": ("bundle", 1.0),
    "punnet": ("punnet", 1.0), "pack": ("pack", 1.0),
}
BASE_LABEL = {"mass": "gm", "volume": "ml", "count": "piece", "bundle": "bundle",
              "punnet": "punnet", "pack": "pack"}


def canon_unit(unit) -> str | None:
    if unit is None:
        return None
    key = re.sub(r"[^a-z]", "", str(unit).lower())
    return UNIT_ALIASES.get(key)


@dataclass(frozen=True)
class Size:
    """A pack size expressed in a base unit (gm, ml, piece, ...).

    ``lo``/``hi`` hold a tolerance range when the size came from text such as
    "450-550 gm"; otherwise they equal ``amount``.
    """
    dim: str
    amount: float
    lo: float
    hi: float

    def __str__(self) -> str:
        label = BASE_LABEL[self.dim]
        amt = self.amount
        if self.dim == "mass" and amt >= 1000:
            label, amt = "kg", amt / 1000
        elif self.dim == "volume" and amt >= 1000:
            label, amt = "ltr", amt / 1000
        if self.lo != self.hi:
            return f"{tidy_number(self.lo)}-{tidy_number(self.hi)} {BASE_LABEL[self.dim]}"
        return f"{tidy_number(amt)} {label}"


def to_size(qty, unit) -> Size | None:
    """Build a Size from a numeric quantity and a unit name (e.g. 0.25, 'kg')."""
    if unit is not None and re.search(r"\d", str(unit)):
        # units such as "250gm" carry the quantity inside them
        return parse_size_text(unit)
    cu = canon_unit(unit)
    if cu is None:
        return None
    try:
        q = parse_number(qty)
    except ValueError:
        return None
    if q is None or q <= 0:
        return None
    dim, factor = UNIT_BASE[cu]
    amt = q * factor
    return Size(dim, amt, amt, amt)


_RANGE = re.compile(r"(\d+(?:\.\d+)?)\s*(?:-|–|to)\s*(\d+(?:\.\d+)?)\s*([a-zA-Z]+)")
_SINGLE = re.compile(r"(\d+(?:\.\d+)?)\s*([a-zA-Z]+)")


def parse_size_text(text) -> Size | None:
    """Find a size in free text: '450-550 gm', 'Approx 75 gm', '1 pc', '250gm'."""
    if text is None:
        return None
    s = str(text)
    m = _RANGE.search(s)
    if m and canon_unit(m.group(3)):
        dim, f = UNIT_BASE[canon_unit(m.group(3))]
        lo, hi = float(m.group(1)) * f, float(m.group(2)) * f
        if lo > hi:
            lo, hi = hi, lo
        return Size(dim, (lo + hi) / 2, lo, hi)
    for m in _SINGLE.finditer(s):
        cu = canon_unit(m.group(2))
        if cu:
            dim, f = UNIT_BASE[cu]
            amt = float(m.group(1)) * f
            return Size(dim, amt, amt, amt)
    return None


def sizes_match(want: Size | None, have: Size | None, tol: float = 0.05) -> bool:
    if want is None or have is None or want.dim != have.dim:
        return False
    if have.lo <= want.amount <= have.hi:
        return True
    return abs(want.amount - have.amount) <= tol * max(want.amount, have.amount)


# --------------------------------------------------------------------------- text

_PAREN = re.compile(r"\([^)]*\)|\[[^\]]*\]")
_TOKEN = re.compile(r"[a-z0-9]+")


def singular(tok: str) -> str:
    if len(tok) <= 3 or tok.endswith("ss"):
        return tok
    if tok.endswith("ies") and len(tok) > 4:
        return tok[:-3] + "y"
    if tok.endswith("ves"):
        return tok[:-3] + "f"          # leaves -> leaf
    if tok.endswith("oes"):
        return tok[:-2]                # tomatoes -> tomato
    if tok.endswith("s"):
        return tok[:-1]
    return tok


class TextNormalizer:
    def __init__(self, cfg: dict):
        self.stop = {singular(w.lower()) for w in cfg.get("stopwords", [])}
        self.tok_syn = {singular(k.lower()): v.lower() for k, v in cfg.get("token_synonyms", {}).items()}
        self.phrases = [(re.compile(r"\b" + re.escape(k.lower()) + r"\b"), v.lower())
                        for k, v in sorted(cfg.get("phrase_synonyms", {}).items(),
                                           key=lambda kv: -len(kv[0]))]

    def tokens(self, text) -> list[str]:
        if text is None:
            return []
        s = str(text).lower().replace("&", " and ")
        for rx, repl in self.phrases:
            s = rx.sub(repl, s)
        out = []
        for t in _TOKEN.findall(s):
            if t.isdigit():
                continue
            t = singular(t)
            t = self.tok_syn.get(t, t)
            if t in self.stop or len(t) < 2:
                continue
            if t not in out:
                out.append(t)
        return out

    def catalogue_profile(self, name: str) -> tuple[list[list[str]], list[str]]:
        """Return (aliases, extra_tokens) for a catalogue product name.

        'Rose Apple/Panneer - Natural' -> aliases [[rose, apple, panneer], [rose, apple], [panneer]]
        Text in brackets ('(For Curry)') becomes extra tokens: they can confirm a
        match but are not required to be present in the farmer's name.
        """
        name = str(name or "")
        extra = []
        for p in _PAREN.findall(name):
            extra += self.tokens(p)
        outside = _PAREN.sub(" ", name)
        aliases = []
        full = self.tokens(outside)
        if full:
            aliases.append(full)
        if "/" in outside:
            for seg in outside.split("/"):
                seg_t = self.tokens(seg)
                if seg_t and seg_t != full and seg_t not in aliases:
                    aliases.append(seg_t)
        return aliases, [t for t in extra if t not in full]

    def farmer_profile(self, name: str) -> tuple[list[str], Size | None]:
        """Return (core tokens, size hint) for a farmer product name.

        'Cauliflower, 1 pc' -> (['cauliflower'], Size(count, 1))
        """
        name = str(name or "")
        hint = parse_size_text(name)
        core = _PAREN.sub(" ", name)
        core = _RANGE.sub(" ", core)
        core = _SINGLE.sub(lambda m: " " if canon_unit(m.group(2)) else m.group(0), core)
        return self.tokens(core), hint
