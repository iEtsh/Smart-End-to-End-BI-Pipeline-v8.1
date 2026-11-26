#!/usr/bin/env python3
"""
PDF_Tables.py - safe table extraction from PDF files (datasheets, PCN / EOL notices, BOM / report exports).

What it does (all generic - nothing is written for one company or one PDF):
  1. Finds tables page by page (ruled tables first, text-aligned tables only as a strict fallback).
  2. Reads ROTATED text (vertical headers) in the right direction:  Type(1)  instead of  )1(epyT.
  3. Expands MERGED cells with the real cell geometry (a Symbol / Unit written once for several rows is repeated for them).
     No "(filled down)" helper columns are needed any more.
  4. Joins a table that continues on the next page (repeated headers are removed) and builds 2-row headers.
  5. REJECTS what is not a table: figures / pinout diagrams, paragraphs cut into columns, grids of pin numbers,
     tables with fewer than MIN_DATA_ROWS data rows, or more than MAX_EMPTY_SHARE empty cells.
  6. CONSOLIDATES tables that have (almost) the same columns into ONE table with the columns  Source table / Source page.

Use from Step1:
    from PDF_Tables import extract_pdf_tables
    tables, report = extract_pdf_tables(path)       # tables = [(label, DataFrame)], all values kept as TEXT
"""
import re
from pathlib import Path

import pandas as pd

MIN_DATA_ROWS = 3          # a table with fewer data rows is not worth a table of its own
MAX_EMPTY_SHARE = 0.60     # more empty cells than this = layout leftover, not data
MIN_SHARED_COLS = 3        # tables are merged when they share at least this many column names ...
MIN_JACCARD = 0.70         # ... and at least this share of all their column names

TEXT_Y_TOL = 4      # sub / superscripts (VDD, VSS, TA) stay on the line of the word they belong to
LINE_S = {"text_y_tolerance": TEXT_Y_TOL}
TEXT_S = {"vertical_strategy": "text", "horizontal_strategy": "text", "snap_tolerance": 3, "join_tolerance": 3,
          "intersection_tolerance": 5, "text_y_tolerance": TEXT_Y_TOL}
PAGE_NO = re.compile(r"^\s*(page\s*)?\d+\s*(of|/)\s*\d+\s*$|^\s*page\s*\d+\s*$|^\s*(doc\s*id|ds)\s*\d+.*rev\s*\d+", re.I)
FIGURE = re.compile(r"^\s*(figure|fig\.?|diagram|chart|schematic)\b", re.I)
CAPTION = re.compile(r"^\s*(table|tableau|tabelle|tabla)\s*\d+", re.I)
FOOTNOTE = re.compile(r"\s*\(\d{1,2}\)")
GENERIC = re.compile(r"^col_\d+$")


# ----------------------------------------------------------------------------
# cell text
# ----------------------------------------------------------------------------
FOOT_TAIL = re.compile(r"\s+\d+\.\s+[A-Z].{35,}$")      # '... 1.2 V  2. Guaranteed by design, not tested in production ...'
FOOT_ROW = re.compile(r"^\d+\.\s+[A-Z]")


def _cell(v):
    if v is None:
        return None
    v = re.sub(r"\s*\n\s*", " ", str(v)).replace("\u00a0", " ").replace("\u00ad", "")
    v = re.sub(r"\s{2,}", " ", v).strip()
    v = FOOT_TAIL.sub("", v).strip()
    return v or None


def _rotated_text(page, bbox):
    """Text of a cell whose letters are rotated 90 degrees. The reading direction comes from the character matrix, so
    ')1(epyT' becomes 'Type(1)'. Returns None when the cell is normal (upright) text."""
    try:
        chars = page.crop(bbox).chars
    except Exception:  # noqa: BLE001
        return None
    rot = [c for c in chars if not c.get("upright", True)]
    if not chars or len(rot) < 0.6 * len(chars):
        return None
    up = chars[0]["matrix"][1] > 0                      # b > 0: the text runs from bottom to top (counter-clockwise)
    size = max(float(chars[0].get("size", 8)), 4.0)
    chars = sorted(rot, key=lambda c: c["x0"])
    lines, cur = [], [chars[0]]
    for c in chars[1:]:
        if c["x0"] - cur[0]["x0"] > size * 0.7:
            lines.append(cur)
            cur = [c]
        else:
            cur.append(c)
    lines.append(cur)
    if not up:
        lines.reverse()                                 # clockwise text: the next line is to the LEFT
    out = []
    for ln in lines:
        ln = sorted(ln, key=lambda c: -c["top"]) if up else sorted(ln, key=lambda c: c["top"])
        out.append("".join(c["text"] for c in ln))
    return " ".join(out)


def _clean_name(h):
    h = FOOTNOTE.sub("", str(h or ""))
    h = re.sub(r"\s{2,}", " ", h).strip(" .:;")
    return h


def _norm(h):
    h = FOOTNOTE.sub("", str(h or "")).lower()
    h = re.sub(r"[^a-z0-9\u0600-\u06ff]+", "", h)
    return h


def _is_number_like(v):
    return v is not None and bool(re.fullmatch(r"[-+\u2013\u2212(]?[$\u20ac\u00a3]?\d[\d,.\s]*[)%]?", v))


def _header_score(row):
    """0..1  how much a row looks like a header: words, few numbers, not many empty cells."""
    cells = [c for c in row if c is not None]
    if len(cells) < max(2, 0.5 * len(row)):
        return 0.0
    words = sum(bool(re.search(r"[A-Za-z\u0600-\u06FF]{2,}", c)) and not _is_number_like(c) for c in cells)
    return (words / len(cells)) * (1 - sum(_is_number_like(c) for c in cells) / len(cells))


# ----------------------------------------------------------------------------
# one table of one page -> grid with orientation fixed and merged cells expanded
# ----------------------------------------------------------------------------
def _grid(page, t, rot_page):
    rows = [list(r) for r in t.extract(y_tolerance=TEXT_Y_TOL)]
    cells = [list(r.cells) for r in t.rows]
    nr = len(rows)
    nc = max(len(r) for r in rows)
    rows = [r + [None] * (nc - len(r)) for r in rows]
    span = [[(cells[r][c] if c < len(cells[r]) else None) for c in range(nc)] for r in range(nr)]
    origin = [[span[r][c] for c in range(nc)] for r in range(nr)]
    if rot_page:
        for r in range(nr):
            for c in range(nc):
                if span[r][c] is not None:
                    txt = _rotated_text(page, span[r][c])
                    if txt is not None:
                        rows[r][c] = txt
    rows = [[_cell(v) for v in r] for r in rows]
    col_x0 = {c: min(span[r][c][0] for r in range(nr) if span[r][c]) for c in range(nc) if any(span[r][c] for r in range(nr))}
    row_top = {r: min(cb[1] for cb in span[r] if cb) for r in range(nr) if any(span[r])}
    merged = 0
    hspan0 = False
    for r in range(nr):                                  # horizontal merges (a title over several columns)
        for c in range(nc):
            if span[r][c] is None and c in col_x0:
                for cc in range(c - 1, -1, -1):
                    cb = span[r][cc]
                    if cb is not None:
                        if cb[2] > col_x0[c] + 1:
                            rows[r][c], span[r][c] = rows[r][cc], cb
                            merged += 1
                            hspan0 = hspan0 or r == 0
                        break
    for r in range(nr):                                  # vertical merges (a Symbol / Unit written once for several rows)
        for c in range(nc):
            if span[r][c] is None and r in row_top:
                for rr in range(r - 1, -1, -1):
                    cb = span[rr][c]
                    if cb is not None:
                        if cb[3] > row_top[r] + 1:
                            rows[r][c], span[r][c] = rows[rr][c], cb
                            merged += 1
                        break
    # how many header rows? a cell of row 0 that spans down into row k means rows 0..k belong to the header
    h = 1
    for c in range(nc):
        cb = origin[0][c]
        if cb is not None:
            for r in range(1, nr):
                if r in row_top and row_top[r] < cb[3] - 1:
                    h = max(h, r + 1)
    if h == 1 and hspan0 and nr > 1 and _header_score(rows[1]) >= 0.6:
        h = 2
    return rows, h, merged


def _caption_above(page, bbox):
    top0 = max(0.0, bbox[1] - 50)
    if bbox[1] - top0 < 8:
        return None
    try:
        txt = page.crop((0, top0, page.width, bbox[1])).extract_text(y_tolerance=TEXT_Y_TOL) or ""
    except Exception:  # noqa: BLE001
        return None
    lines = [ln.strip() for ln in txt.splitlines() if ln.strip()]
    for ln in reversed(lines[-3:]):
        if CAPTION.match(ln) or FIGURE.match(ln):
            return re.sub(r"\s{2,}", " ", ln)[:120]
    return None


def _clean_rows(rows):
    rows = [[_cell(c) for c in r] for r in rows if r]
    rows = [r for r in rows if any(c is not None for c in r)]
    rows = [r for r in rows if not (sum(c is not None for c in r) == 1 and PAGE_NO.match(next(c for c in r if c is not None)))]
    while len(rows) > 2:        # a block of footnotes ('1. Guaranteed by ...') glued under the table is not data
        first = next((c for c in rows[-1] if c is not None), "")
        if FOOT_ROW.match(first) and sum(c is not None for c in rows[-1]) <= max(2, len(rows[-1]) // 3):
            rows.pop()
        else:
            break
    return rows


def _piece_reject(rows, caption, ruled):
    """Why this piece of table is NOT a table (None = fine). Generic structure tests only."""
    if not rows:
        return "empty"
    if caption and FIGURE.match(caption):
        return "figure / diagram"
    first = [c for r in rows[:2] for c in r if c]
    if any(FIGURE.match(c) or re.match(r"^(gure|igure)\s*\d", c) for c in first):
        return "figure / diagram"
    for r in rows[:2]:                                         # 'Figu|r|e 7' cut into pieces -> 'figure7' (only the start of a row counts)
        head = [c for c in r if c][:4]
        g = "".join(head).lower().replace(" ", "")
        cut = bool(head) and sum(len(c) for c in head) / len(head) <= 4          # fragments ('ball', 'ou', 't'), not real words
        if re.match(r"(figure|fig\.?)\d", g) or (cut and re.search(r"ballout|pinout|ballmap|footprint|packageoutline", g)):
            return "figure / diagram"
    allc = [c for r in rows for c in r if c]
    # a diagram cut into pieces leaves many cells that are ONE LETTER ('r', 'e', 'F'); '-', digits and dots are normal table values
    if len(allc) >= 6 and sum(len(c) == 1 and c.isalpha() for c in allc) / len(allc) > 0.30:
        return "figure / diagram (text cut into single letters)"
    width = max(len(r) for r in rows)
    cells = [c for r in rows for c in r if c]
    if not cells:
        return "empty"
    # grid of pin numbers / coordinates (a pinout drawing read as a table)
    short_num = sum(bool(re.fullmatch(r"[\d\s]{1,9}", c)) for c in cells) / len(cells)
    hdr_words = _header_score(rows[0])
    if short_num > 0.5 and hdr_words < 0.5:
        return "grid of numbers (pinout / drawing)"
    # a paragraph cut into columns: a cell ends in the middle of a word and the next one continues it
    split_rows = 0
    for r in rows:
        vals = [c for c in r if c]
        for a, b in zip(vals, vals[1:]):
            if re.search(r"[A-Za-z]$", a) and re.match(r"^[a-z]{2,}", b):
                split_rows += 1
                break
    if len(rows) >= 3 and split_rows / len(rows) >= 0.3:
        return "paragraph text cut into columns"
    if not ruled:
        fill = len(cells) / (len(rows) * width)
        if width > 12 or fill < 0.5 or len(rows) < MIN_DATA_ROWS + 1 or hdr_words < 0.6:
            return "text layout, not a table"
    return None


def _table_reject(t):
    """Tests on a finished (stitched) table."""
    rows = t["rows"]
    if len(rows) < MIN_DATA_ROWS:
        return f"fewer than {MIN_DATA_ROWS} data rows"
    w = len(t["header"])
    cells = sum(c is not None for r in rows for c in r)
    empty = 1 - cells / max(len(rows) * w, 1)
    if empty > MAX_EMPTY_SHARE:
        return f"more than {MAX_EMPTY_SHARE:.0%} of the cells are empty"
    named = [h for h in t["header"] if not GENERIC.match(h)]
    if len(named) < max(2, w // 2):
        if len(rows) < 5 or empty > 0.3:
            return "no usable header"
    return None


# ----------------------------------------------------------------------------
# page -> pieces
# ----------------------------------------------------------------------------
def _pieces(page, rejected):
    rot_page = any(not c.get("upright", True) for c in page.chars)
    out = []
    for strategy, ruled in ((LINE_S, True), (TEXT_S, False)):
        try:
            found = [t for t in page.find_tables(strategy) if len(t.rows) >= 2 and max(len(r.cells) for r in t.rows) >= 2]
        except Exception:  # noqa: BLE001
            found = []
        if not found:
            continue
        for t in found:
            rows, h, merged = _grid(page, t, rot_page)
            cap = _caption_above(page, t.bbox)
            clean = _clean_rows(rows)
            if len(clean) != len(rows):
                h = min(h, len(clean))
            why = _piece_reject(clean, cap, ruled)
            if why:
                rejected.append((page.page_number, why))
                continue
            hh = h if _header_score(clean[0]) >= 0.6 else 0
            out.append({"page": page.page_number, "rows": clean, "h": hh, "ruled": ruled, "caption": cap, "merged": merged})
        break
    return out


def _compose_header(rows, h, width):
    names = []
    for c in range(width):
        parts, seen = [], set()
        for r in rows[:h]:
            v = r[c] if c < len(r) else None
            if v and _norm(v) not in seen:
                seen.add(_norm(v))
                parts.append(v)
        names.append(_clean_name(" | ".join(parts)) or f"col_{c + 1}")
    return names


def _ranges(pages):
    pages = sorted(set(pages))
    out, start, prev = [], pages[0], pages[0]
    for p in pages[1:] + [None]:
        if p is not None and p == prev + 1:
            prev = p
            continue
        out.append(str(start) if start == prev else f"{start}-{prev}")
        start = prev = p
    return ", ".join(out)


def _slug(s, n=28):
    return re.sub(r"[^0-9A-Za-z]+", "_", str(s)).strip("_")[:n] or "table"


# ----------------------------------------------------------------------------
# stitching + consolidation
# ----------------------------------------------------------------------------
def _stitch(pieces):
    tables = []
    for p in pieces:
        width = max(len(r) for r in p["rows"])
        prev = tables[-1] if tables else None
        if prev and prev["pages"][-1] == p["page"] - 1 and width == len(prev["header"]):
            if p["h"] and [_norm(x) for x in _compose_header(p["rows"], p["h"], width)] == [_norm(x) for x in prev["header"]]:
                prev["rows"] += p["rows"][p["h"]:]                       # same header repeated on the next page
                prev["pages"].append(p["page"])
                continue
            if not p["h"]:
                prev["rows"] += p["rows"]                                # continuation without header
                prev["pages"].append(p["page"])
                continue
        if p["h"]:
            header, body = _compose_header(p["rows"], p["h"], width), p["rows"][p["h"]:]
        else:
            header, body = [f"col_{i + 1}" for i in range(width)], p["rows"]
        seen, hdr = {}, []
        for h in header:
            seen[h] = seen.get(h, 0) + 1
            hdr.append(h if seen[h] == 1 else f"{h}_{seen[h]}")
        tables.append({"header": hdr, "rows": [(r + [None] * width)[:width] for r in body], "pages": [p["page"]],
                       "caption": p["caption"], "merged": p["merged"]})
    for t in tables:
        _drop_twin_columns(t)
    return tables


def _drop_twin_columns(t):
    """A title merged over two columns is copied into both ('X' and 'X_2'). When every row of X_2 equals X, X_2 is removed."""
    hdr, rows = t["header"], t["rows"]
    j = 1
    while j < len(hdr):
        m = re.match(r"^(.*)_(\d+)$", hdr[j])
        prev = hdr[j - 1]
        if m and (prev == m.group(1) or prev == f"{m.group(1)}_{int(m.group(2)) - 1}"):
            a = [r[j - 1] for r in rows]
            b = [r[j] for r in rows]
            if any(v is not None for v in b) and all(x == y for x, y in zip(a, b)):
                del hdr[j]
                for r in rows:
                    del r[j]
                continue
        j += 1


def _consolidate(tables, report):
    """Tables with (almost) the same columns -> ONE table with 'Source table' and 'Source page' columns."""
    groups = []
    for t in tables:
        sig = {_norm(h) for h in t["header"] if not GENERIC.match(h) and _norm(h)}
        placed = False
        if len(sig) >= 2:
            for g in groups:
                inter, union = len(sig & g["sig"]), len(sig | g["sig"])
                if inter >= min(MIN_SHARED_COLS, len(sig), len(g["sig"])) and inter / union >= MIN_JACCARD:
                    g["items"].append(t)
                    g["sig"] |= sig
                    placed = True
                    break
        if not placed:
            groups.append({"sig": set(sig), "items": [t]})
    out, used = [], set()

    def unique(name):
        base, k = name, 2
        while name.lower() in used:
            name, k = f"{base}_{k}", k + 1
        used.add(name.lower())
        return name

    for g in groups:
        items = g["items"]
        if len(items) == 1:
            t = items[0]
            df = pd.DataFrame(t["rows"], columns=t["header"]).astype(object)
            base = _slug(t["caption"], 20) if t["caption"] else "table"
            label = unique(f"{base}_p{_ranges(t['pages']).replace(', ', '_')}"[:31])
            out.append((label, df))
            continue
        order, spelling = [], {}
        for t in items:
            for h in t["header"]:
                k = _norm(h)
                if not k or GENERIC.match(h):
                    continue
                if k not in spelling:
                    order.append(k)
                    spelling[k] = {}
                spelling[k][h] = spelling[k].get(h, 0) + 1
        names = {k: max(v, key=v.get) for k, v in spelling.items()}
        frames = []
        for t in items:
            d = pd.DataFrame(t["rows"], columns=t["header"]).astype(object)
            cols = {}
            for h in t["header"]:
                k = _norm(h)
                if k in names and names[k] not in cols:
                    cols[names[k]] = d[h]
            f = pd.DataFrame(cols)
            f["Source table"] = t["caption"] or f"table on page {_ranges(t['pages'])}"
            f["Source page"] = "p" + _ranges(t["pages"]).replace(", ", ",p")      # text label, never a number
            frames.append(f)
        df = pd.concat(frames, ignore_index=True).astype(object)
        df = df[[names[k] for k in order if names[k] in df.columns] + ["Source table", "Source page"]]
        label = unique(("merged_" + "_".join(_slug(names[k], 10) for k in order[:3]))[:31])
        report.append(f"{label}: {len(items)} similar tables (pages {_ranges([p for t in items for p in t['pages']])}) merged into one "
                      f"table of {len(df)} rows; the column 'Source table' tells where every row came from")
        out.append((label, df))
    return out


def extract_pdf_tables(path, consolidate=True):
    import pdfplumber
    report, pieces, rejected = [], [], []
    with pdfplumber.open(path) as pdf:
        for page in pdf.pages:
            pieces += _pieces(page, rejected)
    if not pieces and not rejected:
        return [], ["no tables found (the PDF may be a scan: use OCR, or extract the text instead)"]
    merged_cells = sum(p["merged"] for p in pieces)
    stitched = _stitch(pieces)
    joined = sum(len(t["pages"]) - 1 for t in stitched)
    if joined:
        report.append(f"{joined} table piece(s) that continue on the next page were joined to the table before them")
    if merged_cells:
        report.append(f"{merged_cells} merged cell(s) expanded with the real cell geometry (the value is repeated for every row it covers)")
    kept, reasons = [], {}
    for pno, why in rejected:
        reasons.setdefault(why, []).append(pno)
    for t in stitched:
        why = _table_reject(t)
        if why:
            reasons.setdefault(why, []).append(t["pages"][0])
        else:
            kept.append(t)
    for why, pgs in sorted(reasons.items(), key=lambda x: -len(x[1])):
        report.append(f"rejected {len(pgs)} piece(s): {why} (pages {_ranges(pgs)})")
    if not kept:
        report.append("no real table survived the quality tests")
        return [], report
    if consolidate:
        final = _consolidate(kept, report)
    else:
        final = [(f"table{i}_p{_ranges(t['pages'])}".replace(", ", "_")[:31], pd.DataFrame(t["rows"], columns=t["header"]).astype(object))
                 for i, t in enumerate(kept, 1)]
    report.append(f"{len(final)} table(s) kept from {len(stitched)} found; all values kept as TEXT (the meaning engine in Step 2 decides numbers)")
    return final, report


if __name__ == "__main__":
    import sys
    if len(sys.argv) < 2:
        sys.exit("usage: py PDF_Tables.py file.pdf")
    tabs, rep = extract_pdf_tables(Path(sys.argv[1]))
    for line in rep:
        print(" -", line)
    for lab, df in tabs:
        print(f"\n[{lab}] {len(df)} rows x {df.shape[1]} cols")
        print(df.head(5).to_string())
