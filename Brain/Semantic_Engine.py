#!/usr/bin/env python3
"""
Semantic_Engine.py - decides WHAT every column really is *before* any calculation.

Drop it inside the Brain folder (next to Step1/2/3). It does not need any specific
column name to be written in code: it reads the VALUES (shape, units, ranges, uniqueness,
relations between columns) and uses the header only as a weak hint. Unknown new item types
fall back to the safest behaviour (never sum, never convert, ask the user).

Two small JSON files live next to it and are the ONLY place where vocabulary lives:
  semantic_knowledge.json  - header hints / "unknown" words / date-order rules. Edit freely.
  learned_types.json       - answers you confirmed once; the engine remembers them.

Main calls
  profile = profile_dataframe(df)            # -> {"columns": {...}, "checks": {...}}
  df2, notes = apply_profile(df, profile)    # safe, reversible clean-up (original kept)
  print_profile(profile)
  remember("Lifecycle Risk", "score")        # teach it
Run  py Semantic_Engine.py <file.xlsx|csv>   to profile a file, or without arguments for a self-test.
"""
import json
import re
import sys
import warnings
from datetime import datetime
from pathlib import Path

import numpy as np
import pandas as pd

BRAIN = Path(__file__).resolve().parent
KNOW_FILE = BRAIN / "semantic_knowledge.json"
LEARN_FILE = BRAIN / "learned_types.json"

DEFAULT_KNOWLEDGE = {
    "header_hints": {
        "identifier": ["mpn", "part number", "part no", "p n", "pn", "cpn", "sku", "id", "uid", "code",
                       "item number", "item no", "manufacturer part", "serial",
                       "\u0631\u0642\u0645", "\u0643\u0648\u062f", "\u0645\u0639\u0631\u0641"],
        "count_additive": ["qty", "quantity", "stock", "inventory", "units", "units sold", "pcs", "pieces", "available",
                           "on hand", "moq", "count", "number of", "\u0643\u0645\u064a\u0629", "\u0639\u062f\u062f"],
        "price": ["price", "unit cost", "unit price", "rate per", "\u0633\u0639\u0631"],
        "amount": ["revenue", "sales", "amount", "profit", "income", "spend", "spending", "balance", "salary", "payment",
                   "turnover", "cost", "total", "subtotal", "extended", "grand",
                   "\u0645\u0628\u064a\u0639\u0627\u062a", "\u0625\u064a\u0631\u0627\u062f", "\u0627\u064a\u0631\u0627\u062f",
                   "\u0645\u0628\u0644\u063a", "\u0625\u062c\u0645\u0627\u0644\u064a", "\u0627\u062c\u0645\u0627\u0644\u064a",
                   "\u0631\u0628\u062d", "\u062a\u0643\u0644\u0641\u0629", "\u0631\u0627\u062a\u0628", "\u0642\u064a\u0645\u0629"],
        "total": ["total", "subtotal", "extended", "grand", "\u0625\u062c\u0645\u0627\u0644\u064a", "\u0627\u062c\u0645\u0627\u0644\u064a"],
        "duration": ["years", "year to", "yteol", "lead time", "leadtime", "weeks", "days", "months", "hours", "age",
                     "duration", "\u0639\u0645\u0631", "\u0645\u062f\u0629"],
        "score": ["risk", "score", "rating", "index", "probability", "confidence", "percentile",
                  "\u062a\u0642\u064a\u064a\u0645", "\u062f\u0631\u062c\u0629"],
        "percent": ["percent", "pct", "%", "tolerance", "yield", "margin", "share", "discount", "rate", "ratio",
                    "\u0646\u0633\u0628\u0629", "\u062e\u0635\u0645", "\u0647\u0627\u0645\u0634"],
        "status": ["status", "lifecycle", "stage", "compliance", "compliant", "state", "rohs", "reach", "flag"],
        "date": ["date", "time", "eol", "ltb", "pcn", "created", "updated", "introduc", "effective", "expir", "release",
                 "\u062a\u0627\u0631\u064a\u062e"],
        "ref_list": ["reference", "designator", "refdes", "ref des"],
        # roots of words where a HIGH value is naturally GOOD (satisfaction / net promoter ...): direction is inferred, never asked
        "positive": ["satisf", "csat", "nps", "net promoter", "happiness"],
    },
    "unknown_tokens": ["unknown", "unk", "n/a", "na", "not applicable", "tbd", "unspecified", "undetermined",
                       "not available", "none", "-", "--", "?"],
    "date_order_rules": [["introduc", "eol"], ["introduc", "ltb"]],
}


def load_knowledge():
    k = json.loads(json.dumps(DEFAULT_KNOWLEDGE))
    if KNOW_FILE.exists():
        try:
            user = json.loads(KNOW_FILE.read_text(encoding="utf-8"))
            for key, val in user.items():
                if isinstance(val, dict) and isinstance(k.get(key), dict):
                    for kk, vv in val.items():
                        k[key][kk] = sorted(set(k[key].get(kk, [])) | set(vv))
                else:
                    k[key] = val
        except (OSError, ValueError):
            pass
    else:
        try:
            KNOW_FILE.write_text(json.dumps(DEFAULT_KNOWLEDGE, indent=2, ensure_ascii=False), encoding="utf-8")
        except OSError:
            pass
    return k


KNOW = load_knowledge()


def _learned():
    try:
        return json.loads(LEARN_FILE.read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return {}


def remember(header, kind=None, direction=None):
    """Save an answer of the user (what a column is / whether a HIGH value is bad). Used automatically next time."""
    d = _learned()
    cur = d.get(_norm(header))
    cur = dict(cur) if isinstance(cur, dict) else ({"kind": cur} if cur else {})
    if kind:
        cur["kind"] = kind
    if direction:
        cur["direction"] = direction
    d[_norm(header)] = cur
    LEARN_FILE.write_text(json.dumps(d, indent=2, ensure_ascii=False), encoding="utf-8")


def learned_entry(header):
    v = _learned().get(_norm(header))
    return v if isinstance(v, dict) else ({"kind": v} if v else {})


# ----------------------------------------------------------------------------
# What each kind of column is ALLOWED to do (this is what stops wrong maths)
# ----------------------------------------------------------------------------
POLICY = {
    "identifier":     dict(agg=["count", "distinct_count"], default="distinct_count", as_text=True,
                           note="Code / part number. Kept as TEXT (leading zeros, 1E5, 0805 must survive). Never summed."),
    "row_index":      dict(agg=["count"], default="count", as_text=False, note="Running number, not a quantity."),
    "year":           dict(agg=["count"], default="count", as_text=False, note="A year is a category, not a number to add."),
    "category_number": dict(agg=["count"], default="count", as_text=False,
                            note="Whole numbers with few distinct values (month, rank, 0/1): used as a category, never added up."),
    "count_additive": dict(agg=["sum", "mean", "median", "min", "max"], default="sum", as_text=False,
                           note="A real quantity. Sum is valid ONLY inside one snapshot and one grain (see checks)."),
    "price":          dict(agg=["mean", "median", "min", "max"], default="mean", as_text=False,
                           note="Price per unit is never added across parts."),
    "amount":         dict(agg=["sum", "mean", "median", "min", "max"], default="sum", as_text=False,
                           note="Money / extended amount: summable. Do not also sum the columns it is built from."),
    "duration":       dict(agg=["mean", "median", "min", "max"], default="median", as_text=False,
                           note="Years / weeks / days: describes one item, never added across items."),
    "score":          dict(agg=["mean", "median", "min", "max"], default="mean", as_text=False,
                           note="Score / risk number. Averages only. Direction (high = bad?) must be confirmed."),
    "percent":        dict(agg=["mean", "median", "min", "max"], default="mean", as_text=False,
                           note="Percentage / ratio. Never summed."),
    "measure":        dict(agg=["mean", "median", "min", "max", "sum"], default="mean", as_text=False,
                           note="Number whose meaning is not clear: SAFE default is average, and the user is asked."),
    "spec_value":     dict(agg=["count"], default=None, as_text=False,
                           note="Specification value (Min / Typ / Max next to a Unit column): a real number, but every row has its own unit, so it is never added up or averaged."),
    "quantity_unit":  dict(agg=["min", "max", "median", "count"], default="median", as_text=False,
                           note="Value with a unit (100nF, 5V). Converted to base unit in a new column; original text kept."),
    "eng_notation":   dict(agg=["count"], default="count", as_text=True,
                           note="Engineering shorthand (4k7, 10k, 4R7). Needs the unit from the header, otherwise kept as text."),
    "range_text":     dict(agg=["count"], default="count", as_text=True,
                           note="Range such as '-55 to 125'. Split into min / max columns, original kept."),
    "date":           dict(agg=["min", "max", "count"], default="max", as_text=False, note="Date."),
    "boolean":        dict(agg=["count"], default="count", as_text=False, note="Yes / No flag."),
    "grade_ordinal":  dict(agg=["count"], default="count", as_text=True,
                           note="Letter grade. Order is NOT alphabetical-by-meaning (A..D may end with 'Unknown'). Confirm order."),
    "status":         dict(agg=["count"], default="count", as_text=True,
                           note="Status label. 'Unknown' / 'N/A' / 'None' are real answers here, not empty cells."),
    "category":       dict(agg=["count", "distinct_count"], default="count", as_text=True, note="Category label."),
    "ref_list":       dict(agg=["count"], default="count", as_text=True,
                           note="List of reference designators (R1, R2, C5-C8). Item count can be checked against Qty."),
    "url":            dict(agg=["count"], default="count", as_text=True, note="Link."),
    "email":          dict(agg=["count"], default="count", as_text=True, note="E-mail."),
    "free_text":      dict(agg=["count"], default="count", as_text=True, note="Long text (description / notes)."),
    "empty":          dict(agg=[], default=None, as_text=True, note="No values."),
}

# ----------------------------------------------------------------------------
# Small helpers
# ----------------------------------------------------------------------------
ARABIC_DIGITS = str.maketrans("\u0660\u0661\u0662\u0663\u0664\u0665\u0666\u0667\u0668\u0669\u066c\u066b\u066a", "0123456789,.%")
CUR = re.compile(r"(?:usd|eur|egp|gbp|sar|aed|\$|\u20ac|\u00a3|\u00a5)", re.I)
US_NUM = re.compile(r"^[-+]?(\d{1,3}(,\d{3})+|\d+)(\.\d+)?$")
EU_NUM = re.compile(r"^[-+]?(\d{1,3}(\.\d{3})+|\d+)(,\d+)?$")
SI = {"p": 1e-12, "n": 1e-9, "u": 1e-6, "\u00b5": 1e-6, "\u03bc": 1e-6, "m": 1e-3, "": 1.0, "k": 1e3, "K": 1e3, "M": 1e6, "G": 1e9}
UNIT_RE = re.compile(r"^\s*([-+\u00b1]?\d+(?:[.,]\d+)?)\s*([pnu\u00b5\u03bcmkKMG]?)\s*"
                     r"(\u03a9|ohms?|V|A|F|H|W|Hz|s|\u00b0C|degC|dB|g|m|mil|%)\s*$")
UNIT_DIM = {"\u03a9": "resistance", "ohm": "resistance", "ohms": "resistance", "V": "voltage", "A": "current",
            "F": "capacitance", "H": "inductance", "W": "power", "Hz": "frequency", "s": "time", "\u00b0C": "temperature",
            "degC": "temperature", "dB": "gain", "g": "mass", "m": "length", "mil": "length", "%": "percent"}
RANGE_RE = re.compile(r"^\s*([-+]?\d+(?:\.\d+)?)\s*([A-Za-z\u00b0\u00b5\u03a9%]*)\s*(?:to|~|\u2013|\u2014|\u2026|\.\.|\s-\s)\s*"
                      r"([-+]?\d+(?:\.\d+)?)\s*([A-Za-z\u00b0\u00b5\u03a9%]*)\s*$", re.I)
ENG_RE = re.compile(r"^\d+[RrkKMGuUnp]\d*$")
REF_TOKEN = re.compile(r"^[A-Za-z]{1,3}\d{1,4}$")
REF_RANGE = re.compile(r"^([A-Za-z]{1,3})(\d{1,4})\s*-\s*([A-Za-z]{1,3})?(\d{1,4})$")
DATE_RES = [re.compile(p) for p in (
    r"^\d{4}[-/.]\d{1,2}[-/.]\d{1,2}([ T]\d{1,2}:\d{2}(:\d{2}(\.\d+)?)?(Z|[+-]\d{2}:?\d{2})?)?$",
    r"^\d{1,2}[-/.]\d{1,2}[-/.]\d{4}$",
    r"^\d{1,2}[-/ ][A-Za-z]{3,9}[-/ ,]+\d{2,4}$",
    r"^[A-Za-z]{3,9}\.? \d{1,2},? \d{4}$",
    r"^\d{4}[-/]\d{1,2}$",
    r"^[A-Za-z]{3,9}[- ]\d{4}$",
    r"^[Qq][1-4][- /]\d{4}$",                     # Q1-2025  Q3 2025  Q2/2025   (quarter first)
    r"^\d{4}[- /][Qq][1-4]$")]                     # 2025-Q1  2025 Q3            (year first)
BOOL = {"yes", "no", "true", "false", "y", "n"}

# Short letters + dash + digits (ORD-1000, INV-2025, PRD-10) is a CODE, not a date -
# unless the letters are a real month name (Jan-2025, Sept-25, June-24).
CODE_RE = re.compile(r"^([A-Za-z]{2,5})-(\d+)$")
MONTH_WORDS = {"jan", "feb", "mar", "apr", "may", "jun", "jul", "aug", "sep", "sept", "oct", "nov", "dec",
               "january", "february", "march", "april", "june", "july", "august", "september", "october",
               "november", "december"}
QUARTER_RE = re.compile(r"^(?:[Qq]([1-4])[- /](\d{4})|(\d{4})[- /][Qq]([1-4]))$")
QUARTER_START_MONTH = {1: 1, 2: 4, 3: 7, 4: 10}


def is_code_not_date(v):
    """'ORD-1000' -> True (a code). 'Jan-2025' / 'Q1-2025' -> False (a real period)."""
    m = CODE_RE.match(v) if isinstance(v, str) else None
    return bool(m) and m.group(1).lower() not in MONTH_WORDS


def parse_quarter(v):
    """'Q1-2025' / '2025-Q3' -> Timestamp of the first day of that quarter (Q1 -> 01-01, Q2 -> 04-01, Q3 -> 07-01, Q4 -> 10-01), else None."""
    m = QUARTER_RE.match(v.strip()) if isinstance(v, str) else None
    if not m:
        return None
    q, y = (int(m.group(1)), int(m.group(2))) if m.group(1) else (int(m.group(4)), int(m.group(3)))
    return pd.Timestamp(year=y, month=QUARTER_START_MONTH[q], day=1)


def _norm(h):
    h = re.sub(r"([a-z])([A-Z][a-z])", r"\1 \2", str(h))
    h = re.sub(r"[^a-z0-9%/\u0600-\u06FF]+", " ", h.lower()).strip()
    return re.sub(r"(^|\s)\u0627\u0644(?=[\u0600-\u06FF]{3,})", r"\1", h)      # Arabic 'al-' article


def header_hints(name):
    """Which kinds of hint words appear in the header (weak evidence only)."""
    n = " " + _norm(name) + " "
    out = set()
    for kind, words in KNOW["header_hints"].items():
        for w in words:
            w = _norm(w)
            if (" " + w + " ") in n or (not w.isalnum() and w in n) or (len(w) >= 5 and w in n):
                out.add(kind)
                break
    if "positive" in out and not ({"count_additive", "amount", "price"} & out):
        out.add("score")                    # a satisfaction-style rating is an averaged score, not a count
    return out


def header_unit(name):
    """Unit written in the header:  'Capacitance (uF)', 'Temp [degC]', 'Voltage, V'."""
    m = re.search(r"[\(\[]\s*([^)\]]{1,8})\s*[\)\]]\s*$", str(name))
    if m:
        u = UNIT_RE.match("1" + m.group(1).strip())
        if u:
            return m.group(1).strip()
    return None


def _s(x):
    """One cell -> compact text (Excel numbers keep no '.0', floats never become 1e-05, dates become ISO)."""
    if x is None:
        return None
    if isinstance(x, (bool, np.bool_)):
        return str(x)
    if isinstance(x, (int, np.integer)):
        return str(int(x))
    if isinstance(x, (float, np.floating)):
        if np.isnan(x):
            return None
        if float(x).is_integer() and abs(x) < 1e15:
            return str(int(x))
        return np.format_float_positional(float(x), trim="-")
    if isinstance(x, (pd.Timestamp, datetime)):
        return x.strftime("%Y-%m-%d %H:%M:%S") if (x.hour or x.minute or x.second) else x.strftime("%Y-%m-%d")
    return str(x).strip()


def _as_text(series):
    t = series.map(_s).dropna()
    return t[t != ""]


MINUS_CHARS = "\u2012\u2013\u2014\u2015\u2212\ufe63\uff0d"
MINUS_RE = re.compile(r"(^|[\s(])[" + MINUS_CHARS + r"](?=\s*[\d.])")


def _fix_minus(t):
    """Long dash / real minus sign in front of a number ('\u20130.3', '\u22120.3') -> '-0.3'. A dash BETWEEN numbers ('5\u201310') is untouched."""
    return t.str.replace(MINUS_RE, r"\1-", regex=True)


def _fix_minus_s(v):
    return MINUS_RE.sub(r"\1-", v) if isinstance(v, str) else v


def _num_series(t):
    """Strings -> (numbers or None, info). Never guesses when the column is ambiguous."""
    info = {"percent": False, "currency": False, "ambiguous_comma": False, "decimal_comma_values": 0,
            "mixed_separators": False, "unicode_minus": 0}
    t = t.str.strip().str.translate(ARABIC_DIGITS)
    info["unicode_minus"] = int(t.str.contains(r"(?:^|[\s(])[" + MINUS_CHARS + r"](?=\s*[\d.])", regex=True).sum())
    t = _fix_minus(t)
    neg = t.str.match(r"^\(\s*\d[\d.,\s]*\)$")           # (123) = -123 ; '4.0(1)' footnotes are NOT touched
    t = t.where(~neg, t.str.replace(r"^\(\s*|\s*\)$", "", regex=True))
    info["currency"] = bool(t.str.contains(CUR).mean() > 0.3)
    t = t.str.replace(CUR, "", regex=True).str.replace("\u00b1", "", regex=False).str.replace(r"\s+", "", regex=True)
    info["percent"] = bool(t.str.contains("%").mean() > 0.5)
    t = t.str.replace("%", "", regex=False)
    dc = t.str.fullmatch(r"[-+]?\d+,\d{1,2}")             # '2,00' '12,5': comma + 1-2 digits can only be a decimal comma
    t2 = t.where(~dc, t.str.replace(",", ".", regex=False))
    us, eu = t2.str.match(US_NUM), t.str.match(EU_NUM)
    if us.mean() >= 0.95:
        info["decimal_comma_values"] = int(dc.sum())
        info["mixed_separators"] = bool(dc.any() and t.where(~dc).dropna().str.contains(",").any())
        commas = t2[t2.str.contains(",")]
        if len(commas) and commas.str.match(r"^[-+]?\d{1,3},\d{3}$").all() and not t2.str.contains(r"\.").any():
            info["ambiguous_comma"] = True  # '1,234' = 1234 or 1.234 ?
        vals = pd.to_numeric(t2.where(us).str.replace(",", "", regex=False), errors="coerce")
    elif eu.mean() >= 0.95 and t.str.contains(r",\d{1,2}$|\.\d{3}\.").any():
        info["decimal_comma_values"] = int(t.str.contains(",").sum())
        vals = pd.to_numeric(t.where(eu).str.replace(".", "", regex=False).str.replace(",", ".", regex=False), errors="coerce")
    else:
        return None, info
    return vals.where(~neg, -vals.abs()), info


_NOTE_NUM = re.compile(r"^[-+\u00b1]?\s*\d[\d.,]*\s*%?$")
_PLACEHOLDER = {"-", "--", "\u2013", "\u2014", "n/a", "na", "n.a.", "nil", "none", "null", "tbd", ""}


def numbers_with_notes(series, min_share=0.6):
    """For a column that is MOSTLY numbers plus short notes / formulas ('4.0(1)', 'V DD + 0.3', 'see Table 5'):
    returns (numbers, notes, share, info) or None. Real numbers stay numbers; every non-number goes to the note column, nothing is lost.
    Footnote markers right after a number ('4.0(1)') are kept as the note '(1)'."""
    t = _as_text(series)
    if t.empty:
        return None
    t = t[~t.str.lower().isin(_PLACEHOLDER | NUMERIC_MISSING)]
    if t.empty:
        return None
    t = _fix_minus(t.str.strip())
    fn = t.str.extract(r"^(.*?\d)\s*(\(\d{1,2}\))$")
    core = t.where(fn[0].isna(), fn[0])
    cand = core.str.replace(r"\s+", "", regex=True).str.match(_NOTE_NUM.pattern)
    if cand.sum() < 3 or cand.sum() / len(t) < min_share:
        return None
    nums_c, info = _num_series(core[cand])
    if nums_c is None:
        return None
    nums_c = nums_c[nums_c.notna()]
    if len(nums_c) / len(t) < min_share:
        return None
    if info.get("percent"):
        nums_c = nums_c / 100.0
    nums = pd.Series(np.nan, index=series.index, dtype=float)
    nums.loc[nums_c.index] = nums_c
    notes = pd.Series(None, index=series.index, dtype=object)
    for i in t.index:
        if i in nums_c.index:
            if pd.notna(fn.at[i, 1]):
                notes.at[i] = fn.at[i, 1]
        else:
            notes.at[i] = _s(series.at[i])
    return nums, notes, len(nums_c) / len(t), info


def to_number(series):
    """Public: a text/object column -> (float Series aligned to the input, info) or (None, info) if it is not really numeric.
    Understands \u20130.3 / \u22120.3, 2,00, 1.234,56, $1,200, (50), 5% (-> 0.05). Footnote-like '4.0(1)' stays text."""
    t = _as_text(series)
    t = t[~t.str.lower().isin(NUMERIC_MISSING)]
    if t.empty:
        return None, {}
    nums, info = _num_series(t)
    if nums is None:
        return None, info
    if info.get("percent"):
        nums = nums / 100.0
    out = pd.Series(np.nan, index=series.index, dtype=float)
    out.loc[nums.index] = nums
    return out, info


def _date_share(t):
    return float(np.mean([(not is_code_not_date(v)) and any(r.match(v) for r in DATE_RES) for v in t])) if len(t) else 0.0


PAGE_TOKEN = re.compile(r"^p{1,2}\.?\d+(-\d+)?$", re.I)          # p86  p86-87  p106-108 : page numbers, not components


def _parse_ref_count(v, allow_page=False):
    if not isinstance(v, str):
        return None
    n = 0
    for tok in re.split(r"[,;\s]+", v.strip()):
        if not tok:
            continue
        if PAGE_TOKEN.match(tok) and not allow_page:
            return None
        m = REF_RANGE.match(tok)
        if m:
            n += abs(int(m.group(4)) - int(m.group(2))) + 1
        elif REF_TOKEN.match(tok):
            n += 1
        else:
            return None
    return n


def _is_unknown(v):
    return str(v).strip().lower() in set(KNOW["unknown_tokens"])


NUMERIC_MISSING = {"n/a", "na", "null", "none", "nan", "nil", "-", "--", "?", "tbd", "unknown", "not available", "\u2013", "\u2014"}
ASK_KINDS = {"measure", "count_additive", "amount", "price", "duration", "score", "percent"}
CHECK_NOT_ASKED = ("identifier", "category", "status", "grade_ordinal", "date", "free_text")


def _result(kind, conf, why, **extra):
    p = POLICY[kind]
    r = dict(kind=kind, confidence=round(conf, 2), reasons=list(why), agg_allowed=list(p["agg"]),
             agg_default=p["default"], keep_as_text=p["as_text"], note=p["note"], warnings=[],
             needs_confirmation=False, ask_direction=False, direction=None)
    r.update(extra)
    return r


# ----------------------------------------------------------------------------
# The decision for ONE column
# ----------------------------------------------------------------------------
def infer_column(name, s):
    hints = header_hints(name)
    le = learned_entry(name)
    if le.get("kind") in POLICY:
        r = _result(le["kind"], 0.99, [f"you confirmed '{name}' as {le['kind']} earlier"])
        r["direction"] = le.get("direction")
        r["ask_direction"] = r["kind"] == "score" and not r["direction"]
        return r

    if pd.api.types.is_datetime64_any_dtype(s):
        v = s.dropna()
        r = _result("date", 0.99, ["real date column"], min=str(v.min()) if len(v) else None, max=str(v.max()) if len(v) else None)
        if len(v) and (v > pd.Timestamp.now()).mean() > 0.2:
            r["forecast_dates"] = True
            r["note"] += " Many dates are in the future: they are forecasts/plans, NOT errors or outliers."
        return r
    if pd.api.types.is_bool_dtype(s):
        return _result("boolean", 0.99, ["true/false column"])

    raw = s.dropna()
    was_num = bool(len(raw)) and bool(raw.map(lambda x: isinstance(x, (int, float, np.number)) and not isinstance(x, (bool, np.bool_))).mean() > 0.5)
    t = _as_text(raw)
    n = len(t)
    if n == 0:
        return _result("empty", 1.0, ["no values"])
    uniq = t.nunique()
    ur = uniq / n
    if n > 50000:                                   # patterns are judged on a sample; counts above are exact
        t = t.sample(50000, random_state=0)
    why, warn = [], []
    nums_has_notes = [False]

    def finish(r, nums_info=None):
        if nums_info:
            if nums_info.get("decimal_comma_values"):
                warn.append(f"NOTE: {nums_info['decimal_comma_values']} value(s) use a decimal comma (2,00) and were read as 2.00.")
            if nums_info.get("mixed_separators"):
                warn.append("CHECK: the column mixes decimal commas (2,00) and thousands commas (1,234). Verify a few values.")
            if nums_info.get("unicode_minus"):
                warn.append(f"NOTE: {nums_info['unicode_minus']} value(s) start with a long dash / minus sign and were read as negative numbers.")
        r["warnings"] += warn
        r["unique"], r["rows"] = int(uniq), int(n)
        if r["kind"] in NUMERIC_KINDS and nums_has_notes[0]:
            r["has_notes"] = True
            r["warnings"].append("NOTE: most values are numbers, the rest are notes / formulas. The numbers stay numbers; "
                                 f"the notes are kept in a separate column '{name} (note)'.")
        check = any(w.startswith("CHECK") for w in warn)
        r["needs_confirmation"] = r["kind"] in ASK_KINDS and (r["confidence"] < 0.7 or check)
        if le.get("direction"):                       # you already told me whether HIGH is good or bad for this column
            r["direction"] = le["direction"]
        if r["kind"] == "score" and not r["direction"] and "positive" in hints:
            r["direction"] = "high_is_good"           # satisfaction / csat / nps: higher is better - no need to ask
            r["reasons"].append("header says satisfaction / rating: a HIGH value is GOOD (inferred, not asked)")
        r["ask_direction"] = r["kind"] == "score" and not r["direction"]
        return r

    low = t.str.lower()
    if low.str.match(r"^https?://|^www\.").mean() > 0.8:
        return finish(_result("url", 0.98, ["values start with http/www"]))
    if low.str.match(r"^[^@\s]+@[^@\s]+\.[a-z]{2,}$").mean() > 0.8:
        return finish(_result("email", 0.98, ["values look like e-mail"]))
    if uniq <= 2 and set(low.unique()) <= BOOL:
        return finish(_result("boolean", 0.9, ["only yes/no style values"]))

    # ---- letters-dash-digits codes (ORD-1000, INV-2025, PRD-10): identifier, never a date (unless the letters are a month name)
    if t.map(is_code_not_date).mean() >= 0.9:
        return finish(_result("identifier", 0.9, ["values look like short-letters + dash + digits (ORD-1000): a CODE, not a date"]))

    # ---- dates (strict patterns; version / directive codes such as 2011/65/EU are NOT dates)
    ds = _date_share(t)
    if ds >= 0.9:
        r = _result("date", 0.95 if "date" in hints else 0.85, [f"{ds:.0%} of values match a date pattern"])
        p2 = t[t.str.match(r"^\d{1,2}[-/.]\d{1,2}[-/.]\d{4}$")]
        if len(p2):
            a = p2.str.split(r"[-/.]").str[0].astype(int)
            b = p2.str.split(r"[-/.]").str[1].astype(int)
            if (a <= 12).all() and (b <= 12).all():
                warn.append("CHECK: dates like 03/04/2025 are ambiguous (day/month or month/day). Confirm the order.")
                r["confidence"] = 0.6
            elif (a > 12).any() and (b > 12).any():
                warn.append("CHECK: both day-first and month-first dates appear in this column.")
                r["confidence"] = 0.5
            r["day_first"] = bool((a > 12).any() or not (b > 12).any())
        return finish(r)

    # ---- value + unit  (100nF, 3.3V, 10 kOhm) ; ranges ; engineering shorthand
    tm = t.map(_fix_minus_s)
    um = tm.map(lambda v: UNIT_RE.match(v))
    if um.notna().mean() >= 0.85:
        dims = {UNIT_DIM.get(m.group(3), "?") for m in um.dropna()}
        r = _result("quantity_unit", 0.9, [f"{um.notna().mean():.0%} of values are number + unit"], dimensions=sorted(dims))
        if dims == {"percent"}:
            return finish(_result("percent", 0.9, ["values carry a % sign"]))
        if len(dims) > 1:
            warn.append(f"CHECK: the column mixes different physical quantities {sorted(dims)}.")
        return finish(r)
    rm = tm.map(lambda v: RANGE_RE.match(v))
    if rm.notna().mean() >= 0.7:
        return finish(_result("range_text", 0.88, [f"{rm.notna().mean():.0%} of values look like 'min to max'"]))
    if t.map(lambda v: bool(ENG_RE.match(v))).mean() >= 0.8 and not t.str.fullmatch(r"\d+").all():
        return finish(_result("eng_notation", 0.8, ["values look like 4k7 / 10k / 4R7"]))

    page_like = bool(re.search(r"page|source", str(name), re.I))      # 'Source page', 'Page' columns are never component lists
    rc = t.map(lambda v: _parse_ref_count(v, "ref_list" in hints and not page_like)) if not page_like else pd.Series(np.nan, index=t.index)
    if rc.notna().mean() >= 0.85 and ("ref_list" in hints or (rc.dropna() > 1).mean() > 0.3):
        return finish(_result("ref_list", 0.9 if "ref_list" in hints else 0.75, ["values are lists like R1, R2, C5-C8"]))

    # ---- numbers (placeholders such as N/A or - count as missing, not as text)
    tn = t[~low.reindex(t.index).isin(NUMERIC_MISSING)]
    nums, ninfo = _num_series(tn) if len(tn) else (None, {})
    has_notes = False
    if not (nums is not None and nums.notna().mean() >= 0.95) and len(tn) and not t.str.fullmatch(r"[A-Za-z ]+").all():
        tol = numbers_with_notes(raw if len(raw) == len(t) else raw.loc[t.index], 0.6)
        if tol is not None:
            nums, notes_s, share, ninfo = tol
            nums = nums.dropna()
            has_notes = True
    if nums is not None and (has_notes or nums.notna().mean() >= 0.95):
        nums_has_notes[0] = has_notes
        v = nums.dropna()
        if ninfo.get("percent"):
            pass
        is_int = bool((v == v.round()).all())
        lead0 = bool(t.str.match(r"^0\d+$").any())
        fixed_w = bool(t.str.fullmatch(r"\d+").all() and t.str.len().nunique() == 1 and t.str.len().iloc[0] >= 5)
        if ninfo.get("ambiguous_comma"):
            warn.append("CHECK: every number looks like 1,234 - it may be 1234 (thousands) or 1.234 (decimal comma).")
        money = {"price", "amount"} & hints
        hinted_qty0 = bool({"count_additive", "price", "amount"} & hints)
        if (not lead0 and not has_notes and len(v) >= 3 and not hinted_qty0 and len(v) == len(tn) and is_int
                and np.array_equal(np.sort(v.to_numpy(dtype=float)), np.arange(1, len(v) + 1, dtype=float))):
            # a perfect 1..N running number is checked BEFORE the 'id' header hint, so a serial key
            # ('ID', 'No', '#') is never treated as a business identifier (and is skipped by the duplicate check)
            return finish(_result("row_index", 0.92, ["whole numbers exactly 1..N: a running number (checked before the 'id' header hint)"]))
        if (lead0 or fixed_w) and ur < 0.3:
            return finish(_result("category", 0.8, ["digit codes with leading zeros / fixed width but few distinct values: a coded category, kept as TEXT"]))
        if lead0 or (fixed_w and ur > 0.8) or ("identifier" in hints and ur > 0.6 and not money):
            r = _result("identifier", 0.92 if lead0 else 0.8, ["digits with leading zeros / fixed width / id header: this is a CODE, not a number"])
            if was_num and "identifier" in hints:
                warn.append("CHECK: Excel stored this code as a number: leading zeros may already be lost in the source.")
            return finish(r)
        hinted_qty = bool({"count_additive", "price", "amount"} & hints)
        ur_v = v.nunique() / max(len(v), 1)                      # uniqueness of the NUMBERS (placeholders like '-' are not counted)
        if is_int and ur_v >= 0.85 and len(v) >= 10 and v.min() >= 0 and (v.max() - v.min() + 1) <= 2 * v.nunique() + 2 and v.max() <= 5 * len(v) and not hinted_qty:
            return finish(_result("row_index", 0.85, ["unique whole numbers in a short range (running number / position / pin number)"]))
        if is_int and v.between(1900, 2100).all() and uniq < 150 and not hinted_qty:
            return finish(_result("year", 0.8, ["whole numbers 1900-2100 with few distinct values"]))
        if ninfo.get("percent"):
            return finish(_result("percent", 0.9, ["% sign in the values"], stored_as_fraction=True), ninfo)
        if "percent" in hints and v.between(0, 100).all():
            return finish(_result("percent", 0.75, ["percent-like header and values 0-100"]), ninfo)
        if "total" in hints and money:
            return finish(_result("amount", 0.8, ["total / extended money column"]), ninfo)
        if "price" in hints:
            return finish(_result("price", 0.85, ["price header"]), ninfo)
        if "amount" in hints:
            return finish(_result("amount", 0.85, ["money header (sales / revenue / amount / cost ...)"]), ninfo)
        if ninfo.get("currency"):
            return finish(_result("amount", 0.6, ["currency sign in the values"]), ninfo)
        if "duration" in hints:
            return finish(_result("duration", 0.8, ["header says years / weeks / days / lead time"]), ninfo)
        if "score" in hints:
            r = _result("score", 0.8 if v.between(0, 100).all() else 0.6, ["score / risk header"])
            return finish(r, ninfo)
        if "count_additive" in hints and (v >= 0).all():
            return finish(_result("count_additive", 0.85 if is_int else 0.75, ["quantity header and non-negative numbers"]), ninfo)
        if is_int and uniq <= 12:
            return finish(_result("category_number", 0.7, ["few distinct whole numbers: used as a category"]), ninfo)
        if is_int and (v >= 0).all():
            warn.append("CHECK: whole numbers with no clue in the header: treated as a quantity (added up). Confirm.")
            return finish(_result("count_additive", 0.55, ["non-negative whole numbers, header gives no clue"]), ninfo)
        r = _result("measure", 0.5, ["a number, but nothing says what it counts"])
        warn.append("CHECK: unclear meaning, so it will NOT be summed by default. Say what it is (quantity / price / score ...).")
        return finish(r, ninfo)

    # ---- text columns (never converted)
    spaces = t.str.contains(r"\s").mean()
    avg_len = t.str.len().mean()
    if avg_len > 45 or (spaces > 0.6 and avg_len > 25):
        return finish(_result("free_text", 0.85, ["long text with spaces"]))
    if uniq <= 7 and (t.str.fullmatch(r"[A-Za-z]|\d").all()):
        r = _result("grade_ordinal", 0.8, ["one-character labels (A, B, C, D ...)"], levels=sorted(t.unique()))
        warn.append("CHECK: order of the grades is not known (is A best? is D 'Unknown' rather than worst?).")
        return finish(r)
    mixed = t.str.contains(r"[A-Za-z]").mean() > 0.5 and t.str.contains(r"\d").mean() > 0.5
    if ("identifier" in hints and spaces < 0.3) or (ur > 0.7 and spaces < 0.2 and mixed):
        return finish(_result("identifier", 0.9 if "identifier" in hints else 0.7, ["short code, few spaces, high uniqueness"]))
    if uniq <= max(40, 0.05 * n):
        r = _result("status" if "status" in hints else "category", 0.85 if "status" in hints else 0.75,
                    ["few distinct text labels"], levels=sorted(t.value_counts().index.tolist())[:40])
        wordy = t.str.contains(r"[^\W\d_]{3,}").mean() > 0.5       # name-variant check only for word-like labels, not '25' vs '- 25'
        var = name_variants(t) if (r["kind"] == "category" and wordy) else []   # 'Compliant' / 'Compliant with Exemption' differ on purpose
        if var:
            r["variants"] = var
            warn.append(f"CHECK: {len(var)} name(s) are written in more than one way (e.g. {var[0]}). Not merged automatically.")
        unk = [x for x in t.unique() if _is_unknown(x)]
        if unk:
            r["unknown_labels"] = unk
            r["note"] += f" Words kept as real labels (not emptied): {unk}."
        return finish(r)
    r = _result("category", 0.6, ["many distinct text labels"])
    var = name_variants(t) if t.str.contains(r"[^\W\d_]{3,}").mean() > 0.5 else []
    if var:
        r["variants"] = var
        warn.append(f"CHECK: {len(var)} name(s) are written in more than one way (e.g. {var[0]}). Not merged automatically.")
    return finish(r)


NUMBER_TOKENS = r"\b(i|ii|iii|iv|v|vi|vii|viii|ix|x|\d+|part \d+|vol \d+|special edition)\b"


def name_variants(t, max_groups=20):
    """Same entity spelled differently ('Texas Instruments' vs 'Texas Instruments Inc.'). Reports only."""
    suf = r"\b(inc|incorporated|corp|corporation|co|company|ltd|limited|gmbh|ag|llc|plc|sa|bv)\b\.?"
    key = t.str.lower().str.replace(r"[^\w\s]", " ", regex=True).str.replace(suf, " ", regex=True).str.replace(r"\s+", " ", regex=True).str.strip()
    ks = sorted(set(key), key=len)          # 'murata' also covers 'murata manufacturing' (word-prefix rule)
    root = {}
    for k in ks:
        root[k] = next((r for r in ks if r != k and len(r) >= 4 and k.startswith(r + " ") and root.get(r, r) == r), k)
    g = pd.DataFrame({"v": t, "k": key.map(root), "key": key}).groupby("k")
    out = []
    for rk, grp in g:
        members = grp.drop_duplicates("v")
        # 'Blink' / 'Blink II' / 'Blink III' (or 'Vol 2', 'Part 3', 'Special Edition') are a numbered series, not typos
        keep = [v for v, kv in zip(members["v"], members["key"])
                if kv == rk or re.sub(NUMBER_TOKENS, " ", kv).split() != re.sub(NUMBER_TOKENS, " ", rk).split()]
        if len(keep) > 1:
            out.append(list(keep))
    return out[:max_groups]


NUMERIC_KINDS = {"count_additive", "price", "amount", "duration", "score", "percent", "measure",
                 "category_number", "year", "row_index", "spec_value"}
TEXT_KINDS = {"identifier", "ref_list", "free_text", "url", "email", "eng_notation", "range_text", "quantity_unit",
              "grade_ordinal", "status", "category"}
UNKNOWN_IS_VALUE = {"status", "grade_ordinal"}          # 'Unknown' / 'N/A' / 'None' are answers there, not empty cells
CASE_UNIFY_KINDS = {"status", "category", "grade_ordinal"}
CASE_SENSITIVE_HINT = re.compile(r"symbol|pin|unit", re.I)


def is_case_sensitive(name, series):
    """Short engineering symbols (E / e, mA / MA, VDD, kHz) must never be 'unified' to one capitalisation."""
    if CASE_SENSITIVE_HINT.search(str(name)):
        return True
    s = series.dropna().astype(str)
    return bool(len(s)) and float(s.str.len().mean()) <= 6
MEASURE_KINDS = {"count_additive", "price", "amount", "duration", "score", "percent", "measure"}
AGG_WORDS = {"sum", "mean", "median", "min", "max"}
# the choice list shown to the user when a column is unclear (plain words, no jargon)
KIND_MENU = [
    ("A quantity I can add up (units, stock, count, pieces)", "count_additive"),
    ("A price per unit (never added up)", "price"),
    ("A money total / amount (can be added up)", "amount"),
    ("A time length (years, weeks, days)", "duration"),
    ("A score / risk number", "score"),
    ("A percentage / ratio", "percent"),
    ("A code / part number / ID (kept as text)", "identifier"),
    ("A category / label (text)", "category"),
    ("Another number - just show the average (never added up)", "measure"),
]
PLAIN = {"count_additive": "a quantity (added up)", "price": "a price per unit (averaged)", "amount": "a money amount (added up)",
         "duration": "a time length (median)", "score": "a score / risk (averaged)", "percent": "a percentage (averaged)",
         "measure": "a number of unclear meaning (averaged)", "identifier": "a code / ID (text)", "category": "a category (text)",
         "status": "a status label (text)", "grade_ordinal": "a grade letter (text)", "date": "a date",
         "quantity_unit": "a value with a unit (text + converted copy)", "range_text": "a range (text + min/max copy)",
         "ref_list": "a list of reference designators", "free_text": "long text", "url": "a link", "email": "an e-mail",
         "boolean": "a yes/no flag", "category_number": "a number used as a category", "year": "a year",
         "row_index": "a running number", "eng_notation": "engineering shorthand (text)", "empty": "empty",
         "spec_value": "a specification value (number, not added up)"}


def kind_role(kind, old_role, n_unique=0, n_rows=0):
    """Role used by the Step2/Step3 analysis for a semantic kind. None = keep the role the old logic chose."""
    if kind in MEASURE_KINDS:
        return "measure"
    if kind in ("identifier", "row_index"):
        return "id"
    if kind in ("year", "category_number", "boolean"):
        return "dimension"
    if kind == "spec_value":
        return "text"                      # real numbers in the data, but no chart / total is built from them
    if kind == "date":
        return "date"
    if kind in ("free_text", "url", "email", "ref_list"):
        return "text"
    if kind in ("status", "grade_ordinal", "category", "quantity_unit", "range_text", "eng_notation"):
        if old_role in ("id", "measure", None):
            return "dimension" if n_unique <= max(60, 0.05 * n_rows) else "text"
        return old_role
    return None


def agg_word(kind):
    d = POLICY.get(kind, {}).get("default")
    return d if d in AGG_WORDS else "mean"


def examples(series, k=4):
    t = _as_text(series)
    return list(dict.fromkeys(t.head(200).tolist()))[:k]


# ----------------------------------------------------------------------------
# The whole table: columns + relations between columns
# ----------------------------------------------------------------------------
def profile_dataframe(df, overrides=None):
    """overrides = {column: kind} (answers of the user). Everything else is decided from the data."""
    overrides = overrides or {}
    cols = {}
    for c in df.columns:
        r = infer_column(c, df[c])
        if c in overrides and overrides[c] in POLICY and overrides[c] != r["kind"]:
            keep = {k_: r[k_] for k_ in ("unique", "rows") if k_ in r}
            r2 = _result(overrides[c], 1.0, ["you said so"],
                         direction=r.get("direction") or ("high_is_good" if "positive" in header_hints(c) else None))
            r2.update(keep)
            r2["ask_direction"] = r2["kind"] == "score" and not r2["direction"]
            r = r2
        elif c in overrides:
            r["confidence"], r["needs_confirmation"] = 1.0, False
            r["reasons"] = ["you confirmed it"] + r["reasons"]
        cols[c] = r
    mark_spec_values(df, cols)
    return {"columns": cols, "checks": cross_checks(df, cols)}


SPEC_WORDS = {"min", "max", "typ", "typical", "nom", "nominal", "minimum", "maximum", "limit", "limits", "value", "values"}
SPEC_LABELS = {"parameter", "symbol", "characteristic", "characteristics", "ratings", "rating"}
UNIT_TOKEN = re.compile(r"^(?:[pnu\u00b5\u03bcmkKMG]?(?:\u03a9|ohms?|V|A|F|H|W|Hz|s|B|bit|bits|g|m)|\u00b0C|\u00b0F|dB|dBm|%|ppm|LSB|cycles?|ns|us|ms)(?:/\w+)?$")


HEADER_UNIT = re.compile(r"[\(\[]\s*[pnu\u00b5\u03bcmkKMG]?(?:\u03a9|ohms?|V|A|F|H|W|Hz|s|B|bit|bits|g|m|%|cycles?|ppm|LSB|dB|\u00b0C)(?:/\w+)?\s*[\)\]]"
                         r"|^[pnu\u00b5\u03bcmkKMG]?[AVFHWs]/[pnu\u00b5\u03bcmkKMG]?[A-Za-z]{1,4}$")


def mark_spec_values(df, cols):
    """Table-level decision: numbers in Min / Typ / Max / Value columns next to a Unit column (or a Parameter / Symbol column) are
    specification values: each row has its own unit, so adding or averaging them is meaningless. They stay REAL NUMBERS."""
    unit_col = None
    for c in df.columns:
        n = _norm(c)
        if n in ("unit", "units", "uom"):
            unit_col = c
            break
        t = _as_text(df[c])
        if len(t) >= 3 and t.str.len().max() <= 8 and t.map(lambda v: bool(UNIT_TOKEN.match(v))).mean() >= 0.6:
            unit_col = c
            break
    spec_cols = [c for c in df.columns if (set(_norm(c).split()) & SPEC_WORDS) and cols[c]["kind"] in
                 ("measure", "count_additive", "amount", "price", "duration", "score", "percent", "category_number")
                 and not (header_hints(c) & {"price", "amount", "duration", "score", "count_additive"})]    # 'Min Price' is a price, not a spec
    label_cols = [c for c in df.columns if set(_norm(c).split()) & SPEC_LABELS]
    mm = [c for c in spec_cols if set(_norm(c).split()) & {"min", "max", "typ", "typical", "nom", "nominal", "minimum", "maximum"}]
    # a short list of labelled things (every row a different parameter) whose numbers carry their unit in the HEADER: (kOhm), (us), uA/MHz
    labels_ok = False
    for c, r in cols.items():
        if r["kind"] in ("category", "identifier", "free_text") and r.get("rows") and r["unique"] / r["rows"] >= 0.9 and len(df) <= 60:
            labels_ok = True
            break
    num_cols = [c for c in df.columns if cols[c]["kind"] in ("measure", "count_additive", "duration", "spec_value")]
    unit_headers = [c for c in num_cols if HEADER_UNIT.search(str(c))]
    if num_cols and len(unit_headers) == len(num_cols) and len(num_cols) >= 2 and len(df) <= 60:
        labels_ok = True
    if labels_ok:
        for c in df.columns:
            r = cols[c]
            if r["kind"] in ("measure", "count_additive", "duration") and r["confidence"] <= 0.6 and HEADER_UNIT.search(str(c)) \
                    and not (header_hints(c) & {"price", "amount", "score"}) and c not in spec_cols:
                spec_cols.append(c)
    if spec_cols and (unit_col is not None or (len(mm) >= 2 and label_cols) or labels_ok):
        for c in spec_cols:
            old = cols[c]
            r = _result("spec_value", 0.85, ["Min / Typ / Max / Value column of a specification table"])
            for k_ in ("unique", "rows", "has_notes", "warnings"):
                if k_ in old:
                    r[k_] = old[k_]
            r["warnings"] = [w for w in r.get("warnings", []) if not w.startswith("CHECK")]
            cols[c] = r


def _stem(h):
    return re.sub(r"\b(min|max|minimum|maximum|typ|typical|nom|nominal)\b", "", _norm(h)).strip()


def _numcol(s):
    if pd.api.types.is_numeric_dtype(s):
        return s.astype(float)
    v, _ = to_number(s)
    if v is None:
        tol = numbers_with_notes(s, 0.5)
        v = tol[0] if tol is not None else None
    return v if v is not None else pd.Series(np.nan, index=s.index, dtype=float)


def cross_checks(df, cols):
    out = {"grain": None, "repeated_keys": {}, "total_rows": [], "derived_columns": [], "min_typ_max": [],
           "date_order": [], "qty_vs_reflist": [], "warnings": []}
    num = [c for c, r in cols.items() if r["kind"] in ("count_additive", "price", "amount", "measure", "duration", "score", "percent")]
    nv = {c: _numcol(df[c]) for c in num}

    ids = [c for c, r in cols.items() if r["kind"] == "identifier"] + \
          [c for c, r in cols.items() if r["kind"] == "category" and r.get("unique", 0) > 0.3 * len(df)]
    additive = any(r["kind"] in ("count_additive", "amount") for r in cols.values())
    best = None
    for c in ids:
        if df[c].notna().all() and df[c].is_unique:
            best = ([c], 0)
            break
    if best is None and ids:
        cand = [([a], int(df.duplicated(subset=[a]).sum())) for a in ids]
        for i, a in enumerate(ids):
            for b in ids[i + 1:]:
                cand.append(([a, b], int(df.duplicated(subset=[a, b]).sum())))
        best = min(cand, key=lambda x: x[1]) if cand else None
    if best:
        out["grain"] = {"key": best[0], "duplicate_rows": best[1]}
        if best[1] and additive:
            out["warnings"].append(
                f"CHECK: {best[1]} rows repeat the key {best[0]}. Adding quantities over them would count the same item more than once "
                "(or they are snapshots taken at different times): confirm which row is the valid one.")

    for c, r in cols.items():
        if r["kind"] == "identifier" and r.get("rows") and 0.5 < r["unique"] / r["rows"] < 1:
            d = int(df[c].notna().sum() - df[c].nunique())
            out["repeated_keys"][c] = d
            if (best and best[1] and best[0] == [c]) or not additive:
                continue                      # already reported as the row key above / nothing is added up in this table
            out["warnings"].append(f"CHECK: {d} rows repeat a value of '{c}'. If '{c}' is the item, adding quantities over them counts "
                                   "the same item twice (or they are snapshots taken at different times).")

    txt = [c for c, r in cols.items() if r["kind"] in ("identifier", "category", "status", "free_text")]
    # a TOTAL label is usually written in the FIRST columns, whatever the meaning engine decided they are (id, date, row_index ...):
    # scan the first 3 columns of the table too, otherwise the grand-total row stays and every sum is doubled
    txt = list(dict.fromkeys(list(df.columns[:3]) + txt))
    TOTAL_CELL = re.compile(r"^\s*(grand\s+)?(sub\s*)?totals?\s*:?\s*$|^\s*(\u0627\u0644)?(\u0625\u062c\u0645\u0627\u0644\u064a|\u0627\u062c\u0645\u0627\u0644\u064a|\u0645\u062c\u0645\u0648\u0639)\s*$", re.I)
    for i in list(df.index[-3:]):
        cells_ = [str(df.at[i, c]) for c in txt if pd.notna(df.at[i, c])]
        row_label = " ".join(cells_)
        says_total = any(TOTAL_CELL.match(x) for x in cells_)
        hit = []
        for c in num:
            rest = nv[c].drop(index=i)
            val = nv[c].get(i)
            if pd.notna(val) and rest.sum() and abs(rest.sum() - val) <= 1e-6 * max(1, abs(val)):
                hit.append(c)
        if (says_total and (hit or num)) or (hit and re.search(r"total|sum", row_label, re.I)):
            out["total_rows"].append({"row": i, "label": row_label.strip()[:40], "matches_sum_of": hit})
            out["warnings"].append(f"CHECK: row {i} ('{row_label.strip()[:30]}') is a TOTAL row. It must be excluded from sums or everything is counted twice.")

    small = num[:14]
    sv = {c: nv[c].head(5000) for c in small}
    for c in small:
        for a in small:
            for b in small:
                if len({a, b, c}) < 3 or a > b:
                    continue
                for sym, f in (("*", sv[a] * sv[b]), ("+", sv[a] + sv[b])):
                    ok = sv[c].notna() & f.notna()
                    if ok.sum() >= 5 and np.allclose(sv[c][ok], f[ok], rtol=1e-6, atol=1e-9) and sv[c][ok].abs().sum() > 0:
                        out["derived_columns"].append(f"{c} = {a} {sym} {b}")
    if out["derived_columns"]:
        out["warnings"].append("CHECK: derived columns found (" + "; ".join(out["derived_columns"][:3]) +
                               "). Never add a derived column together with the columns it is built from.")

    groups = {}
    for c in df.columns:
        m = re.search(r"\b(min|minimum|typ|typical|nom|nominal|max|maximum)\b", _norm(c))
        if m:
            groups.setdefault(_stem(c), {})[m.group(1)[:3]] = _numcol(df[c])
    for stem, g in groups.items():
        if "min" in g and "max" in g:
            bad = int((g["min"] > g["max"]).sum())
            if bad:
                out["min_typ_max"].append({"group": stem, "rows_min_gt_max": bad})
                out["warnings"].append(f"CHECK: in '{stem or 'Min / Max'}' {bad} rows have Min greater than Max (swapped columns or extraction error).")

    for a_kw, b_kw in KNOW.get("date_order_rules", []):
        ca = next((c for c in df.columns if a_kw in _norm(c) and cols[c]["kind"] == "date"), None)
        cb = next((c for c in df.columns if b_kw in _norm(c) and cols[c]["kind"] == "date"), None)
        if ca and cb:
            with warnings.catch_warnings():
                warnings.simplefilter("ignore")
                da, db = pd.to_datetime(df[ca], errors="coerce"), pd.to_datetime(df[cb], errors="coerce")
            bad = int((da > db).sum())
            if bad:
                out["date_order"].append({"earlier": ca, "later": cb, "violations": bad})
                out["warnings"].append(f"CHECK: {bad} rows have '{ca}' later than '{cb}'.")

    for rc in [c for c, r in cols.items() if r["kind"] == "ref_list"]:
        k = df[rc].map(_parse_ref_count)
        scored = []
        for q in [c for c in num if cols[c]["kind"] == "count_additive"]:
            ok = k.notna() & nv[q].notna()
            if ok.sum():
                scored.append((float((k[ok] == nv[q][ok]).mean()), q))
        if scored:
            match, q = max(scored)
            if match >= 0.5:
                out["qty_vs_reflist"].append({"qty": q, "reflist": rc, "match": round(match, 3)})
                if match < 1:
                    out["warnings"].append(f"CHECK: '{q}' equals the number of items in '{rc}' for only {match:.0%} of rows.")
    return out


# ----------------------------------------------------------------------------
# Safe, reversible clean-up. The original column is never overwritten.
# ----------------------------------------------------------------------------
def _to_base(v):
    v = _fix_minus_s(v)
    m = UNIT_RE.match(v) if isinstance(v, str) else None
    if not m:
        return (np.nan, None)
    num = float(m.group(1).replace(",", ".").replace("\u00b1", ""))
    unit = m.group(3)
    return (num * SI.get(m.group(2), 1.0), "ohm" if unit in ("\u03a9", "ohm", "ohms") else unit)


def note_columns(df, profile):
    """For numeric columns that also held notes: [(note column name, Series)]. The numbers themselves are converted in Step 2."""
    out = []
    for c, r in profile["columns"].items():
        if r.get("has_notes") and c in df.columns:
            tol = numbers_with_notes(df[c], 0.6)
            if tol is not None and tol[1].notna().any():
                out.append((c, f"{c} (note)", tol[1]))
    return out


def derived_columns(df, profile):
    """Extra NUMERIC copies for text kinds that carry numbers. Returns [(new column, Series, note)]. Originals untouched."""
    out = []
    for c, r in profile["columns"].items():
        if c not in df.columns:
            continue
        k = r["kind"]
        if k == "quantity_unit":
            pairs = df[c].map(lambda v: _to_base(v.strip() if isinstance(v, str) else v))
            out.append((f"{c} (base value)", pairs.map(lambda p: p[0]), f"'{c}' converted to its base unit (nF -> F, kOhm -> ohm ...)"))
            out.append((f"{c} (base unit)", pairs.map(lambda p: p[1]), f"unit of '{c}'"))
        elif k == "range_text":
            mm = df[c].map(lambda v: RANGE_RE.match(_fix_minus_s(v)) if isinstance(v, str) else None)
            out.append((f"{c} (min)", mm.map(lambda m: float(m.group(1)) if m else np.nan), f"lower end of '{c}'"))
            out.append((f"{c} (max)", mm.map(lambda m: float(m.group(3)) if m else np.nan), f"upper end of '{c}'"))
        elif k == "ref_list":
            out.append((f"{c} (item count)", df[c].map(_parse_ref_count), f"number of items listed in '{c}'"))
    return out


def apply_profile(df, profile):
    out, notes = df.copy(), []
    for c, r in profile["columns"].items():
        if r["kind"] == "identifier" and pd.api.types.is_numeric_dtype(out[c]):
            out[c] = out[c].map(lambda x: _s(x) if pd.notna(x) else None)
            notes.append((c, "identifier kept as TEXT"))
        elif r["kind"] in ("status", "grade_ordinal", "category"):
            unk = set(KNOW["unknown_tokens"])
            out[c] = out[c].map(lambda v: v if (pd.isna(v) or str(v).strip().lower() not in unk) else str(v).strip())
    for name, ser, note in derived_columns(out, profile):
        out[name] = ser
        notes.append((name, note))
    return out, notes


def print_profile(profile):
    print(f"\n{'COLUMN':34s} {'WHAT IT IS':15s} {'CONF':5s} {'DEFAULT AGG':14s} NOTES")
    print("-" * 110)
    for c, r in profile["columns"].items():
        flag = "  <-- CONFIRM" if r["needs_confirmation"] else ("  <-- ASK: high = good or bad?" if r.get("ask_direction") and not r.get("direction") else "")
        print(f"{str(c)[:33]:34s} {r['kind']:15s} {r['confidence']:<5} {str(r['agg_default']):14s} {'; '.join(r['reasons'])[:60]}{flag}")
        for w in r["warnings"]:
            print(f"{'':34s}   ! {w}")
    ck = profile["checks"]
    if ck["grain"]:
        print(f"\nRow grain (what makes one row unique): {ck['grain']['key']}  duplicates: {ck['grain']['duplicate_rows']}")
    for w in ck["warnings"]:
        print("  ! " + w)


if __name__ == "__main__":
    if len(sys.argv) > 1:
        p = Path(sys.argv[1])
        data = pd.read_excel(p, sheet_name=None, dtype=object) if p.suffix.lower() in (".xlsx", ".xlsm", ".xls") else {p.stem: pd.read_csv(p, dtype=object)}
        for sh, d in data.items():
            print(f"\n=== {sh} ({len(d)} rows) ===")
            print_profile(profile_dataframe(d))
    else:
        print("Run with a file:  py Semantic_Engine.py yourfile.xlsx   (self-test lives in test_semantic.py)")
