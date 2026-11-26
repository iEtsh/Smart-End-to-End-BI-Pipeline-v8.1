#!/usr/bin/env python3
"""
NEW in v2.2 - the MEANING ENGINE (Semantic_Engine.py, must sit next to this script)
  * Before any calculation it decides what every column IS: code / part number (kept as text, 00123 stays 00123),
    quantity, price, money amount, duration (years / weeks), score / risk, percentage, status, grade, date, value + unit (100nF) ...
  * It asks you ONLY about columns it is not sure of, and remembers your answers in learned_types.json.
  * Only quantities and money are added up. Prices, durations, scores and percentages are averaged / median (written in the
    meta file so Step 3 builds SUM / AVERAGE / MEDIAN correctly).
  * It warns about TOTAL rows, derived columns (Extended = Qty x Price), repeated keys, Min > Max, date order ...
  * Every clean table is also written to a SQLite database  <project>.db  (sheet 'Checks' in the report lists every warning).

Step2_Analyze.py - STEP 2 of 3: smart analysis + safe data preparation for EVERY sheet.

Run:  py Step2_Analyze.py        (then answer every question by typing a NUMBER)

INPUT  (picked for you)
  Projects/<name>/1_Extract/<name>_ready.xlsx      <- the file made by Step1_Extract.py
  (or browse to any Excel / CSV file with the numbers menu)
  ALL sheets of the file are analyzed - nothing is left out.

OUTPUT (in  Projects/<name>/2_Analyze/ )
  <name>_analysis.xlsx : ONE compact report, 3 to 5 sheets (built by Excel_Report.py):
        Executive_&_Model  -> short takeaways, data model (tables / keys / links), LIVE-formula KPIs, driver summaries
        <one sheet per table, at most 3> -> clean data + live formulas (Is_Latest, Gained, INDEX/MATCH names), highlights in place
        Audit_&_Schema     -> column meaning, aggregation rule, quality checks and cleaning log in ONE table
  <clean>.csv          : clean data of each sheet (S1_..., S2_...) - this goes into Power BI
  <name>_meta.json     : what the script understood about EVERY sheet - used by Step 3
  <name>.db            : every table in SQLite

Rules (your data is safe):
  * No row is deleted. Duplicates and unusual values are only MARKED (conditional formatting inside the data sheets).
  * Missing values are NOT filled with made-up numbers.
  * Every change is written in the Audit_&_Schema sheet.
  * Added columns (year, month, ...) are put at the end.

Needs:  py -m pip install pandas numpy openpyxl
"""
import csv
import io
import json
import os
import re
import sqlite3
import string
import sys
import warnings
from contextlib import contextmanager
from datetime import datetime
from pathlib import Path

import numpy as np
import pandas as pd

warnings.filterwarnings("ignore")
try:  # make sure the console can print any character without crashing
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
except Exception:  # noqa: BLE001
    pass

# ============================================================================
# Workspace layout (the same block is in all 3 scripts)
# ============================================================================
BRAIN = Path(__file__).resolve().parent
if str(BRAIN) not in sys.path:
    sys.path.insert(0, str(BRAIN))
try:  # the meaning engine: decides WHAT every column is before any calculation (see Semantic_Engine.py)
    import Semantic_Engine as SE
    SE_ERROR = None
except Exception as _e:  # noqa: BLE001  (the program still works without it, with the basic understanding)
    SE, SE_ERROR = None, str(_e)
ROOT = BRAIN.parent
RAW = ROOT / "Raw_Data"
RAW_SUB = {k: RAW / k for k in ("excel", "csv", "pdf", "web")}
PROJECTS = ROOT / "Projects"
STEP_DIR = {1: "1_Extract", 2: "2_Analyze", 3: "3_PowerBI"}


def ensure_folders():
    for p in list(RAW_SUB.values()) + [PROJECTS]:
        p.mkdir(parents=True, exist_ok=True)


def rel(p):
    try:
        return str(Path(p).resolve().relative_to(ROOT.resolve()))
    except Exception:  # noqa: BLE001
        return str(p)


def banner(text):
    print("\n" + "=" * 70)
    print(text)
    print("=" * 70)

VERSION = "2.3"


def log_step(project, step_no, lines):
    """Append what a step did to Projects/<project>/project_log.txt (a record of the work)."""
    try:
        p = PROJECTS / project / "project_log.txt"
        p.parent.mkdir(parents=True, exist_ok=True)
        with open(p, "a", encoding="utf-8") as f:
            f.write(f"[{datetime.now():%Y-%m-%d %H:%M:%S}] STEP {step_no}\n" + "".join(f"    {x}\n" for x in lines))
    except OSError:
        pass



# ============================================================================
# Menu helpers (numbers only)
# ============================================================================
def ask_number(question, options):
    print("\n" + question)
    for i, text in enumerate(options, 1):
        print(f"  {i}) {text}")
    while True:
        answer = input("Type a number: ").strip()
        if answer.isdigit() and 1 <= int(answer) <= len(options):
            return int(answer)
        print(f"Please type a number from 1 to {len(options)}.")


def ask_text(prompt):
    while True:
        value = input(prompt).strip().strip('"').strip("'")
        if value:
            return value
        print("This cannot be empty.")


def _drives():
    return [Path(f"{c}:\\") for c in string.ascii_uppercase if Path(f"{c}:\\").exists()]


def browse(start, want="file", exts=None, title="Pick a file", page_size=20):
    """Walk through folders with numbers.  0 = go up.  A number = open that folder / pick that file."""
    cur, page = Path(start), 0
    while True:
        if cur is None:  # Windows: list of drives
            items = _drives()
        else:
            try:
                items = [p for p in cur.iterdir()
                         if not p.name.startswith((".", "$")) and
                         (p.is_dir() or (want == "file" and (exts is None or p.suffix.lower() in exts)))]
            except OSError as e:
                print(f"  Cannot open this folder ({e}). Going up.")
                cur = cur.parent
                continue
            items.sort(key=lambda p: (not p.is_dir(), p.name.lower()))
        rows = []
        if want == "folder" and cur is not None:
            rows.append(("[ CHOOSE THIS FOLDER ]", "pick", cur))
        shown = items[page * page_size:(page + 1) * page_size]
        for p in shown:
            rows.append((("[DIR]  " if p.is_dir() else "[FILE] ") + (p.name or str(p)), "dir" if p.is_dir() else "pick", p))
        if (page + 1) * page_size < len(items):
            rows.append((f"Next page  ({page * page_size + len(shown)} of {len(items)} shown)", "next", None))
        if page > 0:
            rows.append(("Previous page", "prev", None))

        print(f"\n{title}")
        print(f"Location: {cur if cur is not None else 'This PC (drives)'}")
        print("  0) [..]  Go UP one folder")
        for i, (label, _, _) in enumerate(rows, 1):
            print(f"  {i}) {label}")
        if not items:
            print("  (nothing to show in this folder)")
        while True:
            a = input("Type a number: ").strip()
            if a.isdigit() and 0 <= int(a) <= len(rows):
                break
            print(f"Please type a number from 0 to {len(rows)}.")
        a = int(a)
        if a == 0:
            page = 0
            if cur is None:
                print("  You are already at the top.")
            elif cur.parent == cur:
                cur = None if os.name == "nt" else cur
            else:
                cur = cur.parent
            continue
        _, action, payload = rows[a - 1]
        if action == "dir":
            cur, page = payload, 0
        elif action == "pick":
            return payload
        elif action == "next":
            page += 1
        elif action == "prev":
            page -= 1


def projects_with(step_no, pattern):
    """Projects that already have output of a step. Newest first: [(project_dir, [files])]."""
    found = []
    for pdir in PROJECTS.glob("*"):
        if pdir.is_dir():
            files = sorted((pdir / STEP_DIR[step_no]).glob(pattern))
            if files:
                found.append((max(f.stat().st_mtime for f in files), pdir, files))
    found.sort(key=lambda t: t[0], reverse=True)
    return [(p, f) for _, p, f in found]


DATA_EXT = (".xlsx", ".xlsm", ".xls", ".ods", ".csv", ".tsv", ".txt", ".json")


def choose_input():
    """Returns (file_path, project_name). The ready files of Step 1 are offered first."""
    ready = []
    for pdir, files in projects_with(1, "*_ready*"):
        files = [f for f in files if f.suffix.lower() in (".xlsx", ".csv")]
        if files:
            ready.append((pdir, files[0]))
    if ready:
        print("\nProjects ready from Step 1 (newest first):")
        opts = [f"{p.name}      <- {rel(f)}" for p, f in ready]
        opts.append("Browse for another file myself")
        pick = ask_number("Which one do you want to analyze?", opts)
        if pick <= len(ready):
            pdir, f = ready[pick - 1]
            return f, pdir.name
    else:
        print("\n(No Step 1 results found yet. Pick a file with the numbers menu.)")
    f = browse(RAW, "file", DATA_EXT, "Pick the data file to analyze:")
    return f, re.sub(r"[^\w\-]+", "_", f.stem).strip("_") or "data"


@contextmanager
def step(R, name):
    """Run one analysis step. If it fails, record it and let the other steps continue."""
    try:
        yield
    except Exception as e:  # noqa: BLE001
        R.setdefault("skipped", []).append((name, f"{type(e).__name__}: {e}"))
        print(f"  (step '{name}' was skipped: {e})")


# ============================================================================
# 1) Load any file
# ============================================================================
EMPTY_TOKENS = {"", "n/a", "na", "nan", "null", "none", "-", "--", "\u2014", "#n/a", "#value!", "#ref!",
                "#div/0!", "nil", "?", "\u063a\u064a\u0631 \u0645\u062a\u0627\u062d", "\u0644\u0627 \u064a\u0648\u062c\u062f"}
ARABIC_DIGITS = str.maketrans("\u0660\u0661\u0662\u0663\u0664\u0665\u0666\u0667\u0668\u0669\u066c\u066b\u066a", "0123456789,.%")


def read_text_file(path):
    raw = path.read_bytes()
    text = None
    for enc in ("utf-8-sig", "utf-8", "cp1256", "cp1252", "latin-1"):
        try:
            text = raw.decode(enc)
            break
        except UnicodeDecodeError:
            continue
    try:
        delim = csv.Sniffer().sniff(text[:20000], delimiters=",;\t|").delimiter
    except Exception:
        delim = "\t" if path.suffix.lower() == ".tsv" else ","
    return pd.read_csv(io.StringIO(text), sep=delim, header=None, dtype=object, keep_default_na=False)


def read_all(path):
    """Read EVERY sheet of the file. Returns [(sheet name, raw table), ...]."""
    ext = path.suffix.lower()
    stem = re.sub(r"[^\w\-]+", "_", path.stem)
    if ext in (".csv", ".tsv", ".txt"):
        return [(stem, read_text_file(path))]
    if ext == ".json":
        df = pd.json_normalize(json.loads(path.read_text(encoding="utf-8"))).astype(object)
        return [(stem, pd.concat([pd.DataFrame([df.columns], columns=df.columns), df], ignore_index=True))]
    if ext in (".xlsx", ".xlsm", ".xltx", ".xls", ".ods", ".xlsb"):
        sheets = pd.read_excel(path, sheet_name=None, header=None, dtype=object)
        return [(str(k), v) for k, v in sheets.items()]
    sys.exit(f"File type not supported: {ext}")


def detect_header_and_trim(raw, log):
    """Find the real header row (skip titles above the table) and drop fully empty rows/columns."""
    raw = raw.replace(r"^\s*$", np.nan, regex=True)
    n_empty_rows = int(raw.isna().all(axis=1).sum())
    n_empty_cols = int(raw.isna().all(axis=0).sum())
    raw = raw.dropna(how="all").dropna(axis=1, how="all").reset_index(drop=True)
    if n_empty_rows or n_empty_cols:
        log.append(("Structure", "-", f"Removed {n_empty_rows} fully empty row(s) and {n_empty_cols} fully empty column(s)",
                    n_empty_rows + n_empty_cols))
    if raw.empty:
        raise ValueError("the sheet is empty")
    width = raw.notna().sum(axis=1).max()
    hdr = 0
    for i in range(min(30, len(raw))):
        row = raw.iloc[i]
        filled = row.notna().sum()
        strs = sum(isinstance(v, str) and not re.fullmatch(r"[\d.,\-\s%]+", v) for v in row)
        if filled >= 0.6 * width and strs >= 0.7 * filled:
            hdr = i
            break
    if hdr > 0:
        log.append(("Structure", "-", f"Skipped {hdr} title row(s) above the table (header is at row {hdr + 1})", hdr))
    header = raw.iloc[hdr].tolist()
    df = raw.iloc[hdr + 1:].reset_index(drop=True)
    names, seen = [], {}
    for i, h in enumerate(header):
        h = re.sub(r"\s+", " ", str(h)).strip() if pd.notna(h) else f"Column {i + 1}"
        if h in seen:
            seen[h] += 1
            h = f"{h} {seen[h]}"
        else:
            seen[h] = 1
        names.append(h)
    df.columns = names
    return df


# ============================================================================
# 2) Clean + detect types
# ============================================================================
CURRENCY = re.compile(r"(egp|usd|eur|sar|aed|le|\u062c\.\u0645|\u062c\u0646\u064a\u0647|\u0631\u064a\u0627\u0644|\u062f\u0631\u0647\u0645|\$|\u20ac|\u00a3|\u00a5)", re.I)
NUM_RE = re.compile(r"^[-+]?(\d{1,3}(,\d{3})+|\d+)(\.\d+)?$")
EU_RE = re.compile(r"^[-+]?(\d{1,3}(\.\d{3})+|\d+)(,\d+)?$")  # 1.234,56


def parse_numeric(s):
    t = s.dropna().astype(str).str.strip().str.translate(ARABIC_DIGITS)
    if t.empty:
        return None, False
    neg = t.str.match(r"^\(.*\)$")
    t2 = t.str.replace(r"[()]", "", regex=True).str.replace(CURRENCY, "", regex=True)
    is_pct = t2.str.contains("%").mean() > 0.5
    t2 = t2.str.replace("%", "", regex=False).str.replace(r"\s+", "", regex=True)
    ok = t2.str.match(NUM_RE)
    if ok.mean() >= 0.92:
        cleaned = t2.where(ok).str.replace(",", "", regex=False)
    else:  # maybe European style: 1.234,56
        eu = t2.str.match(EU_RE)
        if eu.mean() < 0.92 or not t2.str.contains(r",|\.\d{3}\.").any():
            return None, False
        cleaned = t2.where(eu).str.replace(".", "", regex=False).str.replace(",", ".", regex=False)
    vals = pd.to_numeric(cleaned, errors="coerce")
    vals = vals.where(~neg, -vals.abs())
    if is_pct:
        vals = vals / 100
    out = pd.Series(np.nan, index=s.index)
    out.loc[vals.index] = vals
    return out, is_pct


_QUARTER_RE = re.compile(r"^(?:[Qq]([1-4])[- /](\d{4})|(\d{4})[- /][Qq]([1-4]))$")


def _quarter_start(v):
    """'Q1-2025' / '2025-Q3' -> first day of that quarter (Q1 -> 01-01, Q2 -> 04-01, Q3 -> 07-01, Q4 -> 10-01), else NaT."""
    m = _QUARTER_RE.match(v) if isinstance(v, str) else None
    if not m:
        return pd.NaT
    q, y = (int(m.group(1)), int(m.group(2))) if m.group(1) else (int(m.group(4)), int(m.group(3)))
    return pd.Timestamp(year=y, month=3 * (q - 1) + 1, day=1)


def parse_dates(s):
    t = s.dropna().astype(str).str.strip().str.translate(ARABIC_DIGITS)
    if t.empty:
        return None
    looks = t.str.contains(r"[-/.]\d|\d[-/.]|[A-Za-z]{3,}\s?\d|\d\s?[A-Za-z]{3,}", regex=True) | t.str.match(_QUARTER_RE.pattern)
    if looks.mean() < 0.85:
        return None

    def finish(parsed):
        # remove time zone (keep the same clock time) and align with the original index
        if getattr(parsed.dt, "tz", None) is not None:
            parsed = parsed.dt.tz_localize(None)
        return parsed.reindex(s.index)

    # 0) quarter labels (Q1-2025, 2025-Q1): a real time axis, ordered by time in Power BI instead of by text
    qs = pd.to_datetime(t.map(_quarter_start), errors="coerce")
    if qs.notna().mean() >= 0.9:
        return finish(qs)

    # 1) ISO dates like 2026-04-16 or 2026-04-16T01:08:00Z  (year first: NEVER swap day and month)
    if t.str.match(r"^\d{4}-\d{1,2}-\d{1,2}").mean() >= 0.85:
        parsed = pd.to_datetime(t, errors="coerce", format="ISO8601", utc=True)
        if parsed.notna().mean() >= 0.9:
            return finish(parsed)

    # 2) Other formats: decide day-first or month-first from the data (default: day first)
    first = t.head(200).str.extract(r"^(\d{1,2})[-/.](\d{1,2})[-/.]\d{2,4}")
    dayfirst = True
    if first.notna().all(axis=1).any():
        a = pd.to_numeric(first[0], errors="coerce")
        b = pd.to_numeric(first[1], errors="coerce")
        if (b > 12).any() and not (a > 12).any():
            dayfirst = False
    results = []
    for flag in (dayfirst, not dayfirst):
        parsed = pd.to_datetime(t, errors="coerce", dayfirst=flag, format="mixed", utc=True)
        if parsed.notna().mean() >= 0.9:
            return finish(parsed)
        results.append(parsed)
    combined = results[0].fillna(results[1])  # column with mixed day-first and month-first values
    if combined.notna().mean() >= 0.9:
        return finish(combined)
    return None


def _unify_case(df, col, log):
    """Same word written with different capital letters -> one spelling."""
    vc = df[col].dropna()
    if 0 < vc.nunique() <= max(200, len(df) * 0.2):
        key = vc.str.lower()
        best = vc.groupby(key).agg(lambda x: x.value_counts().index[0])
        variants = vc.groupby(key).nunique()
        to_fix = variants[variants > 1].index
        if len(to_fix):
            mapping = {}
            for k in to_fix:
                for v in vc[key == k].unique():
                    mapping[v] = best[k]
            fixed = int(df[col].isin(mapping.keys()).sum())
            df[col] = df[col].map(lambda v: mapping.get(v, v))
            log.append(("Case unify", col, f"Made {len(to_fix)} value(s) consistent (same word, different capital letters)", fixed))


def _keep_as_text(df, col, kind, log):
    """The meaning engine says this column is text (code, status, list ...): trim it, NEVER turn it into a number or a date."""
    s = df[col].astype(object).map(lambda v: SE._s(v) if pd.notna(v) else None)
    before = s.copy()
    s = s.map(lambda v: re.sub(r"\s+", " ", v).strip() if isinstance(v, str) else v)
    changed_ws = int(((before.astype(str) != s.astype(str)) & before.notna()).sum())
    if kind in SE.UNKNOWN_IS_VALUE:
        n_tok = 0     # 'Unknown', 'N/A', 'None' are real answers in a status column: keep them
    else:
        is_empty = s.map(lambda v: isinstance(v, str) and v.lower() in EMPTY_TOKENS)
        n_tok = int(is_empty.sum())
        s = s.where(~is_empty, None)
    s = s.map(lambda v: None if (isinstance(v, str) and v == "") else v).astype(object)
    if changed_ws:
        log.append(("Whitespace", col, "Trimmed extra spaces", changed_ws))
    if n_tok:
        log.append(("Empty tokens", col, "Changed N/A, null, - and similar to real empty cells", n_tok))
    if before.notna().sum() and df[col].map(lambda v: isinstance(v, (int, float)) and not isinstance(v, bool) and pd.notna(v)).mean() > 0.5:
        log.append(("Kept as text", col, f"Meaning engine: {SE.PLAIN.get(kind, kind)} - not converted to a number", int(before.notna().sum())))
    df[col] = s
    if kind in SE.CASE_UNIFY_KINDS and not SE.is_case_sensitive(col, df[col]):
        _unify_case(df, col, log)


def clean_dataframe(df, log, kinds=None, notes_cols=None):
    df = df.copy()
    info = {}
    kinds = kinds or {}
    notes_cols = notes_cols or set()
    note_new = []            # (after column, new column name, Series)
    for col in df.columns:
        s = df[col]
        kind = kinds.get(col) if SE else None
        if kind in (SE.TEXT_KINDS if SE else ()):
            _keep_as_text(df, col, kind, log)
            info[col] = {"type": "text", "percent": False, "kind": kind}
            continue
        if kind in (SE.NUMERIC_KINDS if SE else ()):
            if pd.api.types.is_numeric_dtype(s):
                info[col] = {"type": "number", "percent": False, "kind": kind}
                continue
            if col in notes_cols:                       # mostly numbers + a few notes / formulas -> numbers + a note column
                tol = SE.numbers_with_notes(s, 0.6)
                if tol is not None:
                    nums_t, notes_t, share, ninfo_t = tol
                    log.append(("Type convert", col, f"Text to number ({SE.PLAIN.get(kind, kind)}); {int(notes_t.notna().sum())} note(s) / formula(s) "
                                f"moved to the column '{col} (note)'", int(nums_t.notna().sum())))
                    df[col] = nums_t
                    info[col] = {"type": "number", "percent": False, "kind": kind}
                    if notes_t.notna().any():
                        note_new.append((col, f"{col} (note)", notes_t))
                    continue
            nums, ninfo = SE.to_number(s)
            if nums is not None:
                extra = []
                if ninfo.get("unicode_minus"):
                    extra.append("long dash read as minus")
                if ninfo.get("decimal_comma_values"):
                    extra.append("decimal comma read as decimal point")
                log.append(("Type convert", col, f"Text to number ({SE.PLAIN.get(kind, kind)})" + (" - " + ", ".join(extra) if extra else "") +
                            (" (percent)" if ninfo.get("percent") else ""), int(nums.notna().sum())))
                df[col] = nums
                info[col] = {"type": "number", "percent": bool(ninfo.get("percent")), "kind": kind}
                continue
        if pd.api.types.is_datetime64_any_dtype(s):
            info[col] = {"type": "date", "percent": False}
            continue
        if pd.api.types.is_numeric_dtype(s):
            info[col] = {"type": "number", "percent": False}
            continue
        s = s.astype(object)
        before = s.copy()
        s = s.map(lambda v: re.sub(r"\s+", " ", str(v)).strip() if pd.notna(v) else None)
        changed_ws = int(((before.astype(str) != s.astype(str)) & before.notna()).sum())
        is_empty = s.map(lambda v: isinstance(v, str) and v.lower() in EMPTY_TOKENS)
        n_tok = int(is_empty.sum())
        s = s.where(~is_empty, None).astype(object)
        if changed_ws:
            log.append(("Whitespace", col, "Trimmed extra spaces", changed_ws))
        if n_tok:
            log.append(("Empty tokens", col, "Changed N/A, null, - and similar to real empty cells", n_tok))
        df[col] = s

        nums, pct = parse_numeric(df[col])
        if nums is not None:
            log.append(("Type convert", col, "Text to number" + (" (percent)" if pct else "") +
                        " after removing commas / currency signs", int(nums.notna().sum())))
            df[col] = nums
            info[col] = {"type": "number", "percent": pct}
            continue
        dts = parse_dates(df[col])
        if dts is not None:
            log.append(("Type convert", col, "Text to date", int(dts.notna().sum())))
            df[col] = dts
            info[col] = {"type": "date", "percent": False}
            continue
        low = df[col].dropna().str.lower()
        if len(low) and low.nunique() <= 2 and set(low.unique()) <= {"yes", "no", "true", "false", "y", "n", "0", "1"}:
            m = {"yes": True, "true": True, "y": True, "1": True, "no": False, "false": False, "n": False, "0": False}
            df[col] = df[col].str.lower().map(m)
            info[col] = {"type": "boolean", "percent": False}
            continue
        _unify_case(df, col, log)
        info[col] = {"type": "text", "percent": False}
    for after, name, ser in note_new:
        if name not in df.columns:
            df.insert(list(df.columns).index(after) + 1, name, ser)
            info[name] = {"type": "text", "percent": False, "kind": "category"}
    return df, info


# ============================================================================
# 3) Understand column roles
# ============================================================================
MEASURE_HINTS = ["revenue", "sales", "amount", "total", "profit", "income", "cost", "price", "value", "qty",
                 "quantity", "units", "salary", "spend", "balance", "\u0645\u0628\u064a\u0639\u0627\u062a", "\u0625\u064a\u0631\u0627\u062f",
                 "\u0627\u064a\u0631\u0627\u062f", "\u0645\u0628\u0644\u063a", "\u0625\u062c\u0645\u0627\u0644\u064a", "\u0627\u062c\u0645\u0627\u0644\u064a",
                 "\u0631\u0628\u062d", "\u062a\u0643\u0644\u0641\u0629", "\u0633\u0639\u0631", "\u0643\u0645\u064a\u0629", "\u0642\u064a\u0645\u0629", "\u0631\u0627\u062a\u0628"]
AVG_HINTS = ["price", "rate", "ratio", "percent", "pct", "avg", "average", "score", "age", "rating", "margin",
             "discount", "%", "\u0633\u0639\u0631", "\u0646\u0633\u0628\u0629", "\u0645\u0639\u062f\u0644", "\u062a\u0642\u064a\u064a\u0645", "\u0639\u0645\u0631", "\u062e\u0635\u0645", "\u0647\u0627\u0645\u0634"]
ID_HINTS = ["id", "code", "no.", "number", "num", "sku", "\u0631\u0642\u0645", "\u0643\u0648\u062f", "\u0645\u0639\u0631\u0641"]
GEO_HINTS = ["country", "city", "region", "state", "governorate", "area", "branch", "\u062f\u0648\u0644\u0629", "\u0645\u062f\u064a\u0646\u0629",
             "\u0645\u062d\u0627\u0641\u0638\u0629", "\u0645\u0646\u0637\u0642\u0629", "\u0641\u0631\u0639"]


def has_hint(name, hints):
    n = name.lower()
    return any(h in n for h in hints)


def assign_roles(df, info):
    n = len(df)
    roles = {}
    for col in df.columns:
        t = info[col]["type"]
        nun = df[col].nunique(dropna=True)
        ratio = nun / max(df[col].notna().sum(), 1)
        if t == "date":
            roles[col] = "date"
        elif t == "boolean":
            roles[col] = "dimension"
        elif t == "number":
            s = df[col].dropna()
            is_int = len(s) > 0 and (s == s.round()).all()
            year_like = is_int and s.between(1900, 2100).all() and nun < 150 and not has_hint(col, MEASURE_HINTS)
            if (has_hint(col, ID_HINTS) and ratio > 0.9) or (is_int and ratio > 0.98 and n > 20 and not has_hint(col, MEASURE_HINTS) and (s.max() - s.min() + 1) <= 1.5 * len(s)):
                roles[col] = "id"
            elif year_like:
                roles[col] = "dimension"
            elif is_int and nun <= 12 and not has_hint(col, MEASURE_HINTS):
                roles[col] = "dimension"
            else:
                roles[col] = "measure"
        else:
            if ratio > 0.95 and n > 20:
                v = df[col].dropna().astype(str)
                code_like = (v.str.len().mean() <= 24) and (v.str.contains(r"\s|/|http", regex=True).mean() < 0.2)
                roles[col] = "id" if (has_hint(col, ID_HINTS) or code_like) else "text"
            elif nun <= max(60, 0.05 * n):
                roles[col] = "dimension"
            else:
                roles[col] = "text"
    return roles


def agg_for(col, info):
    """How a measure may be combined. The meaning engine decides (sum / mean / median); the old name hints are only the fallback."""
    a = info[col].get("agg")
    if a in ("sum", "mean", "median", "min", "max"):
        return a
    return "mean" if (info[col].get("percent") or has_hint(col, AVG_HINTS)) else "sum"


def rank_measures(df, roles, info):
    ms = [c for c, r in roles.items() if r == "measure"]

    def score(c):
        s = df[c].dropna()
        sc = 0
        if has_hint(c, MEASURE_HINTS):
            sc += 100
        if agg_for(c, info) == "sum":
            sc += 30
        sc += 20 * (s.notna().sum() / max(len(df), 1))
        sc += min(10, np.log10(abs(s).sum() + 1)) if len(s) else 0
        return sc
    return sorted(ms, key=score, reverse=True)


def fmt(x, pct=False):
    if x is None or (isinstance(x, float) and np.isnan(x)):
        return "-"
    if pct:
        return f"{x * 100:.1f}%"
    ax = abs(x)
    if ax >= 1e9:
        return f"{x / 1e9:.2f}B"
    if ax >= 1e6:
        return f"{x / 1e6:.2f}M"
    if ax >= 1e4:
        return f"{x / 1e3:.1f}K"
    if ax == int(ax):
        return f"{int(x):,}"
    return f"{x:,.2f}"


def iqr_bounds(s):
    q1, q3 = s.quantile(0.25), s.quantile(0.75)
    i = q3 - q1
    lo, hi = q1 - 1.5 * i, q3 + 1.5 * i
    if s.min() >= 0:  # counts / prices cannot be negative
        lo = max(lo, 0)
    return lo, hi



# ============================================================================
# Extra smart steps: wide tables, Excel serial dates, nicer labels
# ============================================================================
MONTH_NAMES = {"jan", "feb", "mar", "apr", "may", "jun", "jul", "aug", "sep", "sept", "oct", "nov", "dec",
               "january", "february", "march", "april", "june", "july", "august", "september",
               "october", "november", "december"}
DATE_NAME = re.compile(r"(date|time|day|created|updated|\u062a\u0627\u0631\u064a\u062e)", re.I)


def is_period_name(name):
    n = str(name).strip().lower()
    if re.fullmatch(r"(19|20)\d{2}", n):
        return True
    if re.fullmatch(r"q[1-4][\s\-_']*((19|20)?\d{2})?", n):
        return True
    m = re.fullmatch(r"([a-z]{3,9})[\s\-_'./]*((19|20)?\d{2})?", n)
    return bool(m and m.group(1) in MONTH_NAMES)


def maybe_unpivot(df, log, auto=False):
    """If months / years / quarters are COLUMNS (wide table), offer to reshape to a long table."""
    pcols = [c for c in df.columns if is_period_name(c)]

    def _is_number_column(ser):
        if pd.api.types.is_numeric_dtype(ser):
            return True
        if SE:                                   # same reader as the rest of the program: (1,250.50)  \u20131012.29  $1,200  5%
            nums, _ = SE.to_number(ser)
            return nums is not None
        return parse_numeric(ser)[0] is not None
    numeric_like = [c for c in pcols if _is_number_column(df[c])]
    if len(numeric_like) < 3:
        return df
    shown = ", ".join(numeric_like[:6]) + (" ..." if len(numeric_like) > 6 else "")
    if auto:
        print(f"  Time periods are in COLUMNS ({shown}) -> reshaped to one row per period (automatic mode).")
        pick = 1
    else:
        pick = ask_number(f"I think time periods are in COLUMNS ({shown}).\n"
                          "Analysis and Power BI work much better with one row per period. What do you want?",
                          ["Reshape the table (recommended)", "Keep it as it is"])
    if pick == 2:
        return df
    ids = [c for c in df.columns if c not in numeric_like]
    vname = "Value" if "Value" not in ids else "Value (reshaped)"
    pname = "Period" if "Period" not in ids else "Period (reshaped)"
    value_kind = None
    if SE:                                       # the new 'Value' column inherits what the period columns already are (money / number)
        votes = []
        for c in numeric_like:
            try:
                k = SE.infer_column(c, df[c])["kind"]
            except Exception:
                continue
            if k in SE.NUMERIC_KINDS and k not in ("row_index", "year", "category_number", "spec_value"):
                votes.append(k)
        if votes:
            top = max(set(votes), key=votes.count)
            value_kind = "amount" if ("amount" in votes and votes.count("amount") >= votes.count(top)) else top
    long = df.melt(id_vars=ids, value_vars=numeric_like, var_name=pname, value_name=vname)
    if value_kind:
        long.attrs["unpivot_value_kind"] = (vname, value_kind)
    before = len(long)
    long = long[long[vname].notna() & (long[vname].astype(str).str.strip() != "")].reset_index(drop=True)
    log.append(("Reshape", ", ".join(numeric_like[:5]) + (" ..." if len(numeric_like) > 5 else ""),
                f"Wide table turned into a long table ({len(numeric_like)} period columns -> '{pname}' + '{vname}'). "
                f"Skipped {before - len(long)} empty period cell(s).", len(long)))
    return long


def fix_serial_dates(df, info, log):
    """Numbers like 45123 in a column named like a date are Excel serial dates."""
    for c in df.columns:
        if info[c]["type"] == "number" and DATE_NAME.search(c):
            s = df[c].dropna()
            if len(s) and (s == s.round()).all() and s.min() >= 20000 and s.max() <= 80000:
                df[c] = pd.Timestamp("1899-12-30") + pd.to_timedelta(df[c], unit="D")
                info[c] = {"type": "date", "percent": False}
                log.append(("Type convert", c, "Excel serial numbers to real dates", int(s.count())))
    return df


def label_key(df, col, info):
    """Whole-number categories are shown as 2, not 2.0."""
    s = df[col]
    if info[col]["type"] == "number":
        v = s.dropna()
        if len(v) and (v == v.round()).all():
            return s.round().astype("Int64").rename(col)
    return s


ROLE_LABELS = {"measure": "Number to analyze (measure)", "dimension": "Category (group by this)",
               "id": "ID (not analyzed)", "text": "Text / ignore", "date": "Date"}


def describe_roles(df, roles, pm, pdate):
    def names(r):
        out = [c for c, v in roles.items() if v == r]
        return ", ".join(out) if out else "-"
    print("\n--- Here is what I understood about your data ---")
    print(f"  Main number to analyze : {pm or '-'}")
    print(f"  Main date              : {pdate or '-'}")
    print(f"  Other numbers          : {', '.join(c for c, v in roles.items() if v == 'measure' and c != pm) or '-'}")
    print(f"  Categories             : {names('dimension')}")
    print(f"  Dates                  : {names('date')}")
    print(f"  IDs                    : {names('id')}")
    print(f"  Text / ignored         : {names('text')}")


def confirm_understanding(df, info, roles, auto=False):
    """Show what the program understood. The user can fix it with numbers before the analysis starts."""
    pm_over, pd_over = None, None
    while True:
        measures = rank_measures(df, roles, info)
        dates = [c for c, r in roles.items() if r == "date"]
        pm = pm_over if pm_over in measures else (measures[0] if measures else None)
        pdt = pd_over if pd_over in dates else (max(dates, key=lambda c: df[c].notna().sum()) if dates else None)
        describe_roles(df, roles, pm, pdt)
        if auto:
            return roles, pm_over, pd_over
        pick = ask_number("Is this correct?",
                          ["Yes, continue", "Change the main number to analyze", "Change the main date",
                           "Change what one column is"])
        if pick == 1:
            return roles, pm_over, pd_over
        if pick == 2:
            if not measures:
                print("There are no number columns to choose from.")
                continue
            pm_over = measures[ask_number("Pick the main number:", measures) - 1]
        elif pick == 3:
            if not dates:
                print("There are no date columns to choose from.")
                continue
            pd_over = dates[ask_number("Pick the main date:", dates) - 1]
        else:
            cols = list(df.columns)
            col = cols[ask_number("Which column?", [f"{c}  (now: {ROLE_LABELS[roles[c]]})" for c in cols]) - 1]
            if info[col]["type"] == "date":
                allowed = ["date", "dimension", "text"]
            elif info[col]["type"] == "number":
                allowed = ["measure", "dimension", "id", "text"]
            else:
                allowed = ["dimension", "id", "text"]
            roles[col] = allowed[ask_number(f"What is '{col}'?", [ROLE_LABELS[a] for a in allowed]) - 1]


# ============================================================================
# 4) Analysis
# ============================================================================
def analyze(df, info, roles, log, pm_override=None, date_override=None):
    n = len(df)
    R = {}
    measures = rank_measures(df, roles, info)
    dates = [c for c, r in roles.items() if r == "date"]
    dims = [c for c, r in roles.items() if r == "dimension"]
    dims = sorted(dims, key=lambda c: (0 if has_hint(c, GEO_HINTS) else 1, df[c].nunique()))
    dims = [c for c in dims if df[c].nunique() >= 2]
    if pm_override in measures:
        measures = [pm_override] + [m for m in measures if m != pm_override]
    primary_date = date_override if date_override in dates else (max(dates, key=lambda c: df[c].notna().sum()) if dates else None)
    primary_measure = measures[0] if measures else None
    R.update(measures=measures, dates=dates, dims=dims, primary_date=primary_date, primary_measure=primary_measure)
    anomalies = []
    R.update(profile=pd.DataFrame(), quality=pd.DataFrame(columns=["Metric", "Value"]), quality_score=0,
             duplicates=pd.DataFrame(), stats=pd.DataFrame(), by_dim={}, hierarchies=[], trend=None)
    insights = []

    def add(cat, pri, text):
        insights.append({"Category": cat, "Priority": pri, "Insight": text})

    with step(R, "Column profile"):
        # ---- Column profile ----
        prof = []
        for c in df.columns:
            s = df[c]
            r = {"Column": c, "Role": roles[c], "Type": info[c]["type"], "Non-Null": int(s.notna().sum()),
                 "Missing": int(s.isna().sum()), "Missing %": round(s.isna().mean() * 100, 2),
                 "Unique": int(s.nunique()), "Unique %": round(s.nunique() / max(s.notna().sum(), 1) * 100, 2)}
            if info[c]["type"] == "number":
                r.update(Min=s.min(), Max=s.max(), Mean=s.mean(), Median=s.median())
            elif info[c]["type"] == "date":
                r.update(Min=s.min(), Max=s.max())
            else:
                top = s.value_counts().head(3)
                r["Top values"] = " | ".join(f"{k} ({v})" for k, v in top.items())
            prof.append(r)
        R["profile"] = pd.DataFrame(prof)

    with step(R, "Quality"):
        # ---- Quality ----
        non_idx = [c for c in df.columns if info[c].get("kind") != "row_index"] or list(df.columns)
        dup_mask = df.duplicated(subset=non_idx, keep="first")
        n_dup = int(dup_mask.sum())
        miss_cells = int(df.isna().sum().sum())
        miss_pct = miss_cells / max(df.size, 1)
        heavy = [c for c in df.columns if df[c].isna().mean() > 0.3]
        const = [c for c in df.columns if df[c].nunique() <= 1]
        score = 100 - min(40, miss_pct * 100 * 1.2) - min(20, n_dup / max(n, 1) * 100)
        score -= min(15, 5 * len(heavy)) + min(10, 3 * len(const))
        score = max(0, round(score, 1))
        R["quality"] = pd.DataFrame([
            ("Rows", n), ("Columns", df.shape[1]), ("Empty cells", miss_cells),
            ("Empty cells %", round(miss_pct * 100, 2)), ("Duplicate rows (marked, not deleted)", n_dup),
            ("Columns with more than 30% empty", ", ".join(heavy) or "None"),
            ("Columns with only one value", ", ".join(const) or "None"),
            ("Data quality score (out of 100)", score)], columns=["Metric", "Value"])
        R["quality_score"] = score
        R["duplicates"] = df[dup_mask].copy().assign(**{"Row #": df[dup_mask].index + 2})

        add("Overview", "High", f"Your data has {n:,} rows and {df.shape[1]} columns. Quality score: {score}/100. "
            f"Found {len(measures)} number column(s), {len(dims)} category column(s) and {len(dates)} date column(s).")
        if primary_date:
            s = df[primary_date].dropna()
            add("Overview", "Med", f"Date range ({primary_date}): {s.min():%Y-%m-%d} to {s.max():%Y-%m-%d} ({(s.max() - s.min()).days:,} days).")
        if n_dup:
            add("Quality", "High", f"{n_dup:,} rows are exact duplicates ({n_dup / n * 100:.1f}%). They are marked in the Duplicates sheet and NOT deleted. "
                "Check them before you trust the totals.")
        if heavy:
            add("Quality", "High", "These columns are more than 30% empty: " + ", ".join(heavy) + ". Use them carefully.")
        if const:
            add("Quality", "Low", "These columns have only one value (not useful for analysis): " + ", ".join(const))

    with step(R, "Stats + outliers"):
        # ---- Stats + outliers ----
        stats_rows, anomalies = [], []
        for c in measures:
            s = df[c].dropna()
            if len(s) < 4:
                continue
            lo, hi = iqr_bounds(s)
            out = df[(df[c] < lo) | (df[c] > hi)]
            skew = s.skew()
            cv = s.std() / s.mean() if s.mean() else np.nan
            stats_rows.append({"Measure": c, "Aggregation used": agg_for(c, info), "Count": len(s), "Sum": s.sum(),
                               "Mean": s.mean(), "Median": s.median(), "Std": s.std(), "Min": s.min(),
                               "P25": s.quantile(.25), "P75": s.quantile(.75), "P95": s.quantile(.95), "Max": s.max(),
                               "Skew": skew, "CV": cv, "Outliers (IQR)": len(out), "Lower fence": lo, "Upper fence": hi})
            for idx, v in out[c].items():
                anomalies.append({"Row #": idx + 2, "Column": c, "Value": v, "Type": "Outlier (IQR)",
                                  "Expected range": f"{fmt(lo)} to {fmt(hi)}"})
            if abs(skew) > 1.5:
                add("Distribution", "Med", f"'{c}' is very uneven (skew={skew:.1f}). The average {fmt(s.mean())} is far from the middle value "
                    f"(median) {fmt(s.median())}. Use the median to see what is normal.")
            if len(out):
                add("Anomaly", "Med" if len(out) / len(s) < 0.05 else "High",
                    f"'{c}': {len(out)} unusual value(s) ({len(out) / len(s) * 100:.1f}%) outside {fmt(lo)} to {fmt(hi)}. See the Anomalies sheet.")
            neg = int((s < 0).sum())
            if neg and has_hint(c, ["price", "qty", "quantity", "age", "units", "\u0633\u0639\u0631", "\u0643\u0645\u064a\u0629", "\u0639\u0645\u0631"]):
                add("Quality", "High", f"'{c}' has {neg} negative value(s). This does not make sense for this kind of column.")
                for idx in df.index[df[c] < 0]:
                    anomalies.append({"Row #": idx + 2, "Column": c, "Value": df.at[idx, c], "Type": "Negative (illogical)", "Expected range": ">= 0"})
        R["stats"] = pd.DataFrame(stats_rows)

    with step(R, "Correlations"):
        # ---- Correlations ----
        corr_pairs = []
        if len(measures) >= 2:
            sub = df[measures].dropna(thresh=max(10, int(n * 0.3)), axis=1)
            pear = sub.corr(method="pearson")
            spear = sub.corr(method="spearman")
            R["corr"] = pear.round(3)
            cols = list(pear.columns)
            for i in range(len(cols)):
                for j in range(i + 1, len(cols)):
                    p, sp = pear.iloc[i, j], spear.iloc[i, j]
                    if pd.notna(p) and max(abs(p), abs(sp if pd.notna(sp) else 0)) >= 0.5:
                        corr_pairs.append((cols[i], cols[j], p, sp))
            corr_pairs.sort(key=lambda x: -abs(x[2]))
            for a, b, p, sp in corr_pairs[:5]:
                kind = "positive (both go up together)" if p > 0 else "negative (when one goes up, the other goes down)"
                strength = "very strong" if abs(p) >= .8 else "strong" if abs(p) >= .65 else "medium"
                add("Correlation", "High" if abs(p) >= .8 else "Med",
                    f"'{a}' and '{b}' have a {strength} {kind} link (Pearson={p:.2f}, Spearman={sp:.2f}). A link does not prove one causes the other.")
        R["corr_pairs"] = pd.DataFrame(corr_pairs, columns=["A", "B", "Pearson", "Spearman"])

    with step(R, "Hidden formulas: A x B = C"):
        # ---- Hidden formulas: A x B = C ----
        top_m = measures[:8]
        formulas = []
        for c in top_m:
            for a in top_m:
                for b in top_m:
                    if a < b and c not in (a, b):
                        sub = df[[a, b, c]].dropna()
                        if len(sub) < 10:
                            continue
                        prod = sub[a] * sub[b]
                        ok = np.isclose(prod, sub[c], rtol=0.02, atol=0.02)
                        if ok.mean() >= 0.85 and (sub[c].abs() > 0).any():
                            formulas.append((c, a, b, ok.mean()))
                            for idx in sub.index[~ok][:200]:
                                anomalies.append({"Row #": idx + 2, "Column": c, "Value": df.at[idx, c],
                                                  "Type": f"Breaks rule {c} = {a} x {b}", "Expected range": f"about {fmt(prod[idx])}"})
        seen_f = set()
        for c, a, b, m in sorted(formulas, key=lambda x: -x[3]):
            if c in seen_f:
                continue
            seen_f.add(c)
            add("Business rule", "High", f"Found a rule: '{c}' is about '{a}' x '{b}' in {m * 100:.1f}% of rows. Rows that break the rule "
                "are in the Anomalies sheet (maybe discounts or typing mistakes).")

    with step(R, "Hierarchies"):
        # ---- Hierarchies ----
        hier = []
        # notes / units / source-page columns of a specification table are not business levels: no drill-down is suggested for them,
        # and no drill-down at all when the table has no number that can be analysed
        NOT_LEVEL = re.compile(r"(\(note\)|\(base unit\)|\bunit|source page|source table)\s*$", re.I)
        h_dims = [c for c in dims if not NOT_LEVEL.search(str(c))] if measures else []
        for a in h_dims:
            for b in h_dims:
                if a != b and df[a].nunique() > df[b].nunique():
                    g = df.dropna(subset=[a, b]).groupby(a)[b].nunique()
                    if len(g) > 2 and (g == 1).mean() >= 0.98:
                        hier.append((b, a))
        R["hierarchies"] = hier
        for parent, child in hier[:4]:
            add("Structure", "Low", f"Each '{child}' belongs to one '{parent}' (hierarchy: {parent} > {child}). Good for drill-down in the dashboard.")

    with step(R, "Dimensions x main measure"):
        # ---- Dimensions x main measure ----
        by_dim = {}
        if primary_measure and dims:
            pm, how = primary_measure, agg_for(primary_measure, info)
            for d in dims[:5]:
                g = df.groupby(label_key(df, d, info), dropna=True)[pm].agg(["count", how]).rename(columns={how: f"{how.title()} of {pm}", "count": "Rows"})
                g = g.sort_values(f"{how.title()} of {pm}", ascending=False)
                if how == "sum" and g.iloc[:, 1].sum():
                    g["Share %"] = (g.iloc[:, 1] / g.iloc[:, 1].sum() * 100).round(2)
                    g["Cumulative %"] = g["Share %"].cumsum().round(2)
                g = g.head(100).reset_index()
                by_dim[d] = g
                if len(g) >= 3:
                    best, worst = g.iloc[0], g.iloc[-1]
                    bname, wname = g[d].iloc[0], g[d].iloc[-1]
                    col = g.columns[2]
                    msg = f"By '{d}': the highest '{pm}' is '{bname}' ({fmt(best[col])})"
                    if "Share %" in g:
                        msg += f", which is {best['Share %']:.1f}% of the total"
                        top3 = g["Share %"].head(3).sum()
                        n80 = int((g["Cumulative %"] < 80).sum() + 1)
                        msg += f". The top 3 give {top3:.1f}%. {n80} of {len(g)} groups make 80% (Pareto rule)"
                    if worst[col] and worst[col] > 0:
                        msg += f". The lowest is '{wname}' ({fmt(worst[col])}), so the top is {best[col] / worst[col]:.1f}x bigger."
                    add("Segments", "High", msg)
        R["by_dim"] = by_dim

    with step(R, "Trend"):
        # ---- Trend ----
        trend = None
        if primary_date and primary_measure:
            pm, how = primary_measure, agg_for(primary_measure, info)
            t = df.dropna(subset=[primary_date, pm]).copy()
            span_days = (t[primary_date].max() - t[primary_date].min()).days if len(t) else 0
            freq = "M" if span_days > 90 else "D"
            t["_p"] = t[primary_date].dt.to_period(freq)
            trend = t.groupby("_p")[pm].agg(how).to_frame(pm)
            trend["Rows"] = t.groupby("_p")[pm].count()
            trend.index = trend.index.to_timestamp()
            if len(trend) >= 3:
                trend["MoM %" if freq == "M" else "DoD %"] = (trend[pm].pct_change() * 100).round(2)
                trend["Moving Avg (3)"] = trend[pm].rolling(3).mean()
                y = trend[pm].values.astype(float)
                x = np.arange(len(y))
                slope, _ = np.polyfit(x, y, 1)
                r2 = np.corrcoef(x, y)[0, 1] ** 2 if np.std(y) > 0 else 0
                unit = "month" if freq == "M" else "day"
                span = f"from {fmt(y[0])} in {trend.index[0]:%Y-%m} to {fmt(y[-1])} in {trend.index[-1]:%Y-%m}"
                if r2 < 0.1:
                    add("Trend", "High", f"'{pm}' has NO clear straight-line trend over time (R2={r2:.2f}). It goes up and down ({span}).")
                else:
                    direction = "going UP" if slope > 0 else "going DOWN"
                    add("Trend", "High", f"'{pm}' is {direction} over time (R2={r2:.2f}, "
                        f"{'strong' if r2 >= 0.5 else 'weak'} trend). It changes by about {fmt(slope)} per {unit} ({span}).")
                last_date = t[primary_date].max()
                if freq == "M" and last_date.day < (last_date + pd.offsets.MonthEnd(0)).day:
                    add("Trend", "Med", f"The last period ({trend.index[-1]:%Y-%m}) is not complete: data ends on {last_date:%Y-%m-%d}. "
                        "Its low value may be misleading.")
                if how == "sum":
                    trend["Avg per record"] = (trend[pm] / trend["Rows"]).round(4)
                    rc = trend["Rows"]
                    if rc.mean() and rc.std() / rc.mean() > 0.5:
                        add("Trend", "High", f"The number of records per period changes a lot ({int(rc.min())} to {int(rc.max())}), "
                            f"so the total of '{pm}' mostly follows the record count. Look at 'Avg per record' in the Trend sheet.")
                add("Trend", "Med", f"Best period: {trend[pm].idxmax():%Y-%m} ({fmt(trend[pm].max())}). "
                    f"Worst period: {trend[pm].idxmin():%Y-%m} ({fmt(trend[pm].min())}).")
                z = (trend[pm] - trend[pm].mean()) / (trend[pm].std() or 1)
                for ts, row in trend[abs(z) > 2.5].iterrows():
                    add("Anomaly", "Med", f"Unusual period for '{pm}': {ts:%Y-%m} with {fmt(row[pm])} (z-score {z[ts]:.1f}).")
                    anomalies.append({"Row #": "-", "Column": pm, "Value": row[pm], "Type": f"Period spike {ts:%Y-%m}",
                                      "Expected range": f"average {fmt(trend[pm].mean())}"})
                if freq == "M" and len(trend) >= 24:
                    moy = trend.groupby(trend.index.month)[pm].mean()
                    idx = (moy / moy.mean()).round(2)
                    add("Seasonality", "Med", f"Seasonality: month {int(idx.idxmax())} is usually the strongest (x{idx.max():.2f} of average) "
                        f"and month {int(idx.idxmin())} the weakest (x{idx.min():.2f}).")
        R["trend"] = trend.reset_index().rename(columns={"_p": "Period", "index": "Period"}) if trend is not None else None

    with step(R, "Empty cells that are not random"):
        # ---- Empty cells that are not random ----
        miss_cols = [c for c in df.columns if 0 < df[c].isna().mean() <= 0.3 and df[c].isna().sum() >= 5]
        for c in miss_cols[:3]:
            if primary_measure and c != primary_measure and info[primary_measure]["type"] == "number":
                a = df.loc[df[c].isna(), primary_measure].mean()
                b = df.loc[df[c].notna(), primary_measure].mean()
                if pd.notna(a) and pd.notna(b) and b and abs(a / b - 1) > 0.3:
                    add("Quality", "Low", f"When '{c}' is empty, the average '{primary_measure}' is {fmt(a)} (otherwise {fmt(b)}). The empty cells are not random.")

    for name, why in R.get("skipped", []):
        add("Skipped", "Med", f"The step '{name}' could not run and was skipped ({why}). The other steps are not affected.")

    pri = {"High": 0, "Med": 1, "Low": 2}
    insights.sort(key=lambda r: pri[r["Priority"]])
    R["insights"] = pd.DataFrame(insights)
    R["anomalies"] = pd.DataFrame(anomalies) if anomalies else pd.DataFrame(columns=["Row #", "Column", "Value", "Type", "Expected range"])
    return R


def add_date_parts(df, primary_date, info, roles, log):
    if not primary_date:
        return df, []
    d = df[primary_date]
    new = {
        f"{primary_date} Year": d.dt.year,
        f"{primary_date} Quarter": "Q" + d.dt.quarter.astype("Int64").astype(str),
        f"{primary_date} Month No": d.dt.month,
        f"{primary_date} Month": d.dt.strftime("%b"),
        f"{primary_date} YearMonth": d.dt.strftime("%Y-%m"),
    }
    added = []
    for k, v in new.items():
        df[k] = v.where(d.notna())
        info[k] = {"type": "number" if k.endswith(("Year", "Month No")) else "text", "percent": False, "derived": True}
        roles[k] = "dimension"
        added.append(k)
    log.append(("Derived", ", ".join(added), f"Added time columns made from '{primary_date}' (for Power BI)", int(d.notna().sum())))
    return df, added


# ============================================================================
# 4b) SMART PART: what KIND of sheet is this? (snapshot log / master list / records)
#     and how do the sheets connect to each other?
# ============================================================================
SNAP_NAME = re.compile(r"(captur|snapshot|snap\b|as[_ ]?of|scrap|fetch|crawl|collected|sampled|synced)", re.I)
LABEL_NAME = re.compile(r"(^|[^a-z])(name|title|label|caption|description)([^a-z]|$)|\u0627\u0633\u0645|\u0639\u0646\u0648\u0627\u0646|\u0648\u0635\u0641", re.I)
KEY_NAME = re.compile(r"(^|[^a-z])(id|code|key|no|num|number|sku|ref)([^a-z]|$)|\u0631\u0642\u0645|\u0643\u0648\u062f", re.I)


def table_name(label, used):
    """A safe table name for Power BI / DAX (letters, digits, underscore)."""
    base = re.sub(r"[^\w]+", "_", str(label), flags=re.A).strip("_") or "Table"
    if not base[0].isalpha():
        base = "T_" + base
    name, k = base[:40], 2
    while name.lower() in used:
        name = f"{base[:36]}_{k}"
        k += 1
    used.add(name.lower())
    return name


def _cluster_runs(ts):
    """Per-row timestamps (a scraper stamps every row) -> one time per capture RUN: a new run starts
    after a gap much bigger than the usual gap between neighbouring rows."""
    u = pd.Series(sorted(ts.dropna().unique()))
    if len(u) < 4:
        return None
    gaps = u.diff().dt.total_seconds()
    thr = min(max(float(gaps.dropna().median()) * 5, 10.0), 60.0)
    run = (gaps > thr).cumsum()
    start = u.groupby(run).transform("min")
    return dict(zip(u, start)), int(run.nunique())


def _capture_times(tt, n):
    """Returns (capture time of every row, was it grouped into runs?)."""
    if tt.nunique() > 0.3 * tt.notna().sum():
        c = _cluster_runs(tt)
        if c and 3 <= c[1] <= 0.5 * n:
            return tt.map(c[0]), True
    return tt, False


def make_snapshot(df, info, roles, K, T, strict=True):
    """Check (strict) or force (strict=False) that column K = the items, column T = when they were captured.
    Returns (snapshot dict, reason). The dict is None when the sheet is not a snapshot log."""
    n = len(df)
    tb, bucketed = _capture_times(df[T], n)
    u_t, u_k = tb.nunique(), df[K].nunique()
    if u_t < 3 or u_k < 2:
        return None, f"'{T}' has fewer than 3 different capture times or '{K}' has fewer than 2 items"
    pair = pd.DataFrame({K: df[K], "_t": tb}).dropna()
    if strict and n / u_k < 3:
        return None, f"each '{K}' value appears only {n / u_k:.1f} times on average (a snapshot log repeats the same items)"
    uniq = len(pair.drop_duplicates()) / max(len(pair), 1)
    if strict and uniq < 0.9:
        return None, f"the same '{K}' is recorded several times at the same moment"
    measures = [c for c in df.columns if roles.get(c) == "measure" and c not in (K, T)]
    d = pd.DataFrame({K: df[K], "_t": tb})
    for m in measures:
        d[m] = df[m]
    d = d.dropna(subset=[K, "_t"]).sort_values([K, "_t"])
    g = d.groupby(K, sort=False)
    cumulative, levels, neg = [], [], {}
    for m in measures:
        diff = g[m].diff().dropna()
        if len(diff) >= 5 and (diff >= 0).mean() >= 0.85 and (diff > 0).mean() >= 0.1:
            cumulative.append(m)
            neg[m] = int((diff < 0).sum())
        else:
            levels.append(m)
    hint = bool(SNAP_NAME.search(T))
    if strict and not (hint or cumulative):
        return None, "the numbers do not behave like running totals and the date column does not look like a capture time"
    snap = {"key": K, "time": (f"{T} (snapshot)" if bucketed else T), "time_src": T, "bucketed": bucketed,
            "cumulative": cumulative, "levels": levels, "negative_steps": neg, "name_hint": hint,
            "n_times": int(u_t), "n_keys": int(u_k), "_series": tb if bucketed else None}
    return snap, ("capture times grouped into runs; " if bucketed else "") + \
        ("date column is named like a capture time" if hint else "numbers behave like running totals")


def detect_snapshot(df, info, roles):
    """A SNAPSHOT LOG records the same items again and again at different moments (one row per item per capture).
    Adding its rows together counts every item many times. Returns (snapshot dict or None, reason)."""
    n = len(df)
    dates = [c for c in df.columns if roles.get(c) == "date"]
    keys = [c for c in df.columns if roles.get(c) in ("id", "dimension", "text") and info[c]["type"] in ("text", "number")]
    if n < 12 or not dates:
        return None, "no date column" if not dates else "too few rows"
    best, why = None, "no column repeats over time"
    for T in dates:
        for K in keys:
            u_k = df[K].nunique()
            if u_k < 2 or u_k >= 0.9 * n or n / u_k < 3:
                continue
            snap, reason = make_snapshot(df, info, roles, K, T, True)
            if snap is None:
                why = reason
                continue
            score = (snap["name_hint"], bool(KEY_NAME.search(K)), u_k)
            if best is None or score > best[0]:
                best = (score, snap, reason)
    return (best[1], best[2]) if best else (None, why)


def apply_snapshot_time(df, info, roles, snap):
    """When per-row timestamps were grouped into capture runs, the run time becomes a real column."""
    if snap.get("_series") is not None:
        col = snap["time"]
        df[col] = snap["_series"].reindex(df.index)
        info[col] = {"type": "date", "percent": False, "derived": True}
        roles[col] = "date"
    snap.pop("_series", None)
    return df


def detect_label(df, info, roles, snap=None):
    """The column that holds the human NAME of each thing (puzzle title, product name ...)."""
    n = len(df)
    target = snap["n_keys"] if snap else n
    best = None
    for c in df.columns:
        if info[c]["type"] != "text" or roles.get(c) in ("date", "measure"):
            continue
        if snap and c in (snap["key"], snap["time"]):
            continue
        s = df[c].dropna().astype(str)
        if len(s) < 0.8 * n or target < 3:
            continue
        u = s.nunique()
        if not (0.9 * target <= u <= 1.05 * target):
            continue
        if snap and df.groupby(snap["key"])[c].nunique().max() > 1:
            continue
        if s.str.contains(r"https?://|www\.", regex=True).mean() > 0.3:
            continue
        spaces = s.str.contains(r"\s").mean()
        hint = bool(LABEL_NAME.search(c))
        if not hint and not (s.str.len().mean() > 6 and spaces > 0.3):
            continue
        score = (hint, spaces, s.str.len().mean())
        if best is None or score > best[0]:
            best = (score, c)
    return best[1] if best else None


def add_snapshot_deltas(df, info, roles, snap, log):
    K, T = snap["key"], snap["time"]
    d = df.sort_values([K, T])
    snap["delta"] = {}
    for m in snap["cumulative"]:
        col = f"{m} (gained)"
        while col in df.columns:
            col += " 2"
        df[col] = d.groupby(K, sort=False)[m].diff().reindex(df.index)
        info[col] = {"type": "number", "percent": False, "derived": True}
        roles[col] = "measure"
        snap["delta"][m] = col
        log.append(("Derived", col, f"New column: how much '{m}' grew since the previous snapshot of the same '{K}' "
                                    "(safe to add up over time; the first snapshot of each item is left empty)", int(df[col].notna().sum())))
    return df


def asof_totals(df, K, T, m):
    """Total of m at every capture, counting each item with its newest known value (as-of)."""
    cells = df[K].nunique() * df[T].nunique()
    if cells > 40_000_000:
        return df.groupby(T)[m].sum()
    p = df.pivot_table(index=T, columns=K, values=m, aggfunc="last")
    return p.ffill().sum(axis=1)


def snapshot_summary(df, snap):
    """Numbers + plain-English sentences about a snapshot log. Totals use each item's NEWEST value."""
    K, T = snap["key"], snap["time"]
    times = sorted(df[T].dropna().unique())
    ft, lt = times[0], times[-1]
    latest = df.sort_values(T).groupby(K, sort=False).tail(1)
    first = df[df[T] == ft].drop_duplicates(subset=K, keep="last")        # an item recorded twice at the same moment counts once
    gaps = pd.Series(times).diff().dropna()
    gap_txt = ""
    if len(gaps):
        h = gaps.median().total_seconds() / 3600
        gap_txt = (f", about every {h * 60:.0f} minute(s)" if h < 1 else f", about every {h:.0f} hour(s)") if h < 48 else f", about every {h / 24:.0f} day(s)"
    out = {"n_times": len(times), "first": str(ft), "last": str(lt), "keys_first": int(first[K].nunique()),
           "keys_last": int(df[K].nunique()), "measures": {}}
    F = [f"This sheet is a SNAPSHOT LOG: {len(times)} snapshots{gap_txt} (from {pd.Timestamp(ft):%Y-%m-%d} to {pd.Timestamp(lt):%Y-%m-%d}) "
         f"of {out['keys_last']:,} '{K}' item(s). The same items are recorded again at every snapshot, so adding all rows together "
         f"would count each item many times. Every total in the dashboard counts each item ONCE, with its newest value."]
    if out["keys_last"] > out["keys_first"]:
        F.append(f"{out['keys_last'] - out['keys_first']:,} new '{K}' item(s) appeared after the first snapshot "
                 f"({out['keys_first']:,} then, {out['keys_last']:,} now).")
    for m in snap["cumulative"] + snap["levels"]:
        tf, tl = float(first[m].sum()), float(latest[m].sum())
        per = latest.groupby(K)[m].sum().sort_values(ascending=False)
        e = {"first_total": tf, "latest_total": tl, "kind": "cumulative" if m in snap["cumulative"] else "level"}
        if per.sum():
            e["top3_share"] = float(per.head(3).sum() / per.sum())
            e["top_key"] = str(per.index[0])
        out["measures"][m] = e
        txt = f"'{m}' now: {fmt(tl)}"
        if tf:
            txt += f" (first snapshot: {fmt(tf)}, change {tl - tf:+,.0f}, {(tl - tf) / abs(tf) * 100:+.0f}%)"
        F.append(txt + ".")
        if e.get("top3_share") and len(per) >= 6 and e["top3_share"] >= 0.4:
            F.append(f"The top 3 '{K}' items bring {e['top3_share'] * 100:.0f}% of '{m}' (newest values).")
        if m in snap["cumulative"] and snap["negative_steps"].get(m):
            F.append(f"'{m}' went DOWN between two snapshots {snap['negative_steps'][m]:,} time(s) although it is a running total: check those rows.")
    out["findings"] = F
    return out


def snapshot_patch(R, df, info, roles, log, snap):
    """Re-do the parts of the analysis that are wrong for a snapshot log (sums of all rows)."""
    K, T = snap["key"], snap["time"]
    latest = df.sort_values(T).groupby(K, sort=False).tail(1).sort_index().reset_index(drop=True)
    R2 = analyze(latest, info, roles, [], None, T)
    ins = R["insights"]
    ins = ins[~ins["Category"].isin(["Trend", "Seasonality", "Segments", "Anomaly", "Distribution", "Overview"])]
    seg = R2["insights"][R2["insights"]["Category"] == "Segments"].copy()
    seg["Insight"] = seg["Insight"].str.replace("By '", "Newest values, by '", n=1, regex=False)
    summ = snapshot_summary(df, snap)
    top = pd.DataFrame([{"Category": "Snapshots", "Priority": "High", "Insight": t} for t in summ["findings"]])
    R["insights"] = pd.concat([top, seg, ins], ignore_index=True)
    R["by_dim"] = R2["by_dim"]
    ms = [m for m in snap["cumulative"] + snap["levels"]][:3]
    tr = pd.DataFrame({"Items captured": df.groupby(T)[K].nunique()})
    for m in ms:
        tr[f"{m} (total, each item at its newest value)"] = asof_totals(df, K, T, m)
    for m, dc in snap.get("delta", {}).items():
        if m in ms:
            tr[f"{m} (gained since previous snapshot)"] = df.groupby(T)[dc].sum()
    R["trend"] = tr.reset_index().rename(columns={T: "Snapshot time"})
    R["anomalies"] = R["anomalies"][~R["anomalies"]["Type"].astype(str).str.startswith(("Outlier", "Period spike"))]
    return summ


def link_sheets(results, log_print=True):
    """Find how the sheets connect: a column of one sheet whose values all exist in a column of another
    sheet that has ONE row per value (many-to-one). Returns a list of relationships."""
    cands = []
    for ia, A in enumerate(results):
        for ib, B in enumerate(results):
            if ia == ib:
                continue
            dfa, dfb = A["df"], B["df"]
            for cb in dfb.columns:
                sb = dfb[cb].dropna()
                if len(sb) < 3 or sb.nunique() < 0.98 * len(sb) or len(sb) < 0.9 * len(dfb):
                    continue
                if B["roles"].get(cb) in ("measure", "date") and not KEY_NAME.search(cb):
                    continue
                if B["info"][cb]["type"] not in ("text", "number") or B["info"][cb].get("percent"):
                    continue
                setb = set(sb.map(lambda v: str(int(v)) if isinstance(v, (int, float, np.integer, np.floating)) and float(v).is_integer() else str(v).strip()))
                for ca in dfa.columns:
                    if A["roles"].get(ca) in ("measure", "date") and not KEY_NAME.search(ca):
                        continue
                    if A["info"][ca]["type"] not in ("text", "number") or A["info"][ca].get("percent"):
                        continue
                    sa = dfa[ca].dropna()
                    if sa.nunique() < 3:
                        continue
                    seta = set(sa.map(lambda v: str(int(v)) if isinstance(v, (int, float, np.integer, np.floating)) and float(v).is_integer() else str(v).strip()))
                    inter = len(seta & setb)
                    contain, cover = inter / len(seta), inter / len(setb)
                    if contain < 0.95 or cover < 0.3:
                        continue
                    na, nb = re.sub(r"[\W_]+", "", ca.lower()), re.sub(r"[\W_]+", "", cb.lower())
                    toks_a, toks_b = set(re.findall(r"[a-z]{3,}", ca.lower())), set(re.findall(r"[a-z]{3,}", cb.lower()))
                    sim = 1.0 if na == nb else 0.5 if (na in nb or nb in na) else 0.3 if toks_a & toks_b else 0.0
                    score = 0.5 * contain + 0.3 * cover + 0.2 * sim
                    if score < 0.65:
                        continue
                    one_to_one = sa.nunique() >= 0.98 * len(sa)
                    if one_to_one and len(dfa) < len(dfb):
                        continue  # keep the bigger / earlier sheet on the many side
                    if one_to_one and len(dfa) == len(dfb) and ia > ib:
                        continue
                    cands.append((score, ia, ib, ca, cb, contain, cover))
    cands.sort(key=lambda t: -t[0])
    parent = list(range(len(results)))

    def find(x):
        while parent[x] != x:
            parent[x] = parent[parent[x]]
            x = parent[x]
        return x
    rels, seen_pairs = [], set()
    for score, ia, ib, ca, cb, contain, cover in cands:
        pair = frozenset((ia, ib))
        if pair in seen_pairs or find(ia) == find(ib):
            continue
        seen_pairs.add(pair)
        parent[find(ia)] = find(ib)
        rels.append({"from_idx": ia, "from_col": ca, "to_idx": ib, "to_col": cb,
                     "match_pct": round(contain * 100, 1), "covers_pct": round(cover * 100, 1)})
    # same data type on both sides (Power BI refuses a relationship between text and number)
    for r in rels:
        A, B = results[r["from_idx"]], results[r["to_idx"]]
        ta, tb = A["info"][r["from_col"]]["type"], B["info"][r["to_col"]]["type"]
        whole = all(float(v).is_integer() for res, c in ((A, r["from_col"]), (B, r["to_col"]))
                    if res["info"][c]["type"] == "number" for v in res["df"][c].dropna().head(2000))
        if ta == tb == "number" and whole:
            continue
        for res, c in ((A, r["from_col"]), (B, r["to_col"])):
            col = res["df"][c]
            res["df"][c] = col.map(lambda v: (str(int(v)) if isinstance(v, (int, float, np.integer, np.floating)) and float(v).is_integer() else str(v).strip()) if pd.notna(v) else None)
            if res["info"][c]["type"] != "text":
                res["log"].append(("Type convert", c, "Number to text so it matches the linked column in another sheet", int(col.notna().sum())))
            res["info"][c] = {"type": "text", "percent": False}
            res["roles"][c] = "id"
    return rels
# ============================================================================
# 5) Write outputs  (ONE report for the whole file, every sheet inside)
# ============================================================================
JARGON = re.compile(r"skew|z-?score|iqr|fence|pearson|spearman|\bR2\b|\bstd\b|percentile|kurtosis|moving avg", re.I)


def plain_insights(ins):
    """Insights without statistics words (Skewness, z-score, IQR ...): only plain statements are passed on to the dashboard."""
    if ins is None or len(ins) == 0:
        return ins
    keep = ~ins["Insight"].astype(str).str.contains(JARGON) & ~ins["Category"].isin(["Distribution", "Skipped"])
    return ins[keep]


def slug(s, n=30):
    return re.sub(r"[^\w\-]+", "_", str(s)).strip("_")[:n] or "sheet"


def _excel_protect(xw):
    """Text such as '= 2.0 to A' must stay text, never a formula (Excel would report a corrupt file)."""
    try:
        import Excel_Safe as ES
        ES.protect_text_cells(xw.book)
    except ImportError:
        for ws in xw.book.worksheets:
            for row in ws.iter_rows():
                for c in row:
                    if c.data_type == "f":
                        c.data_type = "s"


def _excel_finish(path):
    try:
        import Excel_Safe as ES
        ES.hide_text_number_warnings(path)
    except ImportError:
        pass


def write_sqlite(results, rels, out_dir, stem, src_file, meaning_df, checks_df):
    """Every clean table goes into ONE SQLite file (<project>.db) so it can be queried with SQL. Python's built-in sqlite3 only."""
    db = out_dir / f"{stem}.db"
    if db.exists():
        db.unlink()
    used, names, counts = set(), [], {}

    def tname(label):
        base = re.sub(r"[^0-9A-Za-z_]+", "_", str(label)).strip("_") or "table"
        base = ("t_" + base) if base[0].isdigit() else base
        name, k = base, 2
        while name.lower() in used:
            name, k = f"{base}_{k}", k + 1
        used.add(name.lower())
        return name

    def q(x):
        return '"' + str(x).replace('"', '""') + '"'

    con = sqlite3.connect(db)
    try:
        for res in results:
            df, info = res["df"].copy(), res["info"]
            for c in df.columns:
                if pd.api.types.is_datetime64_any_dtype(df[c]):
                    df[c] = df[c].dt.strftime("%Y-%m-%d %H:%M:%S" if info[c].get("has_time") else "%Y-%m-%d")
                elif info[c]["type"] == "boolean":
                    df[c] = df[c].map(lambda v: None if pd.isna(v) else int(bool(v)))
                elif str(df[c].dtype) in ("Int64", "Float64"):
                    df[c] = df[c].astype(object).where(df[c].notna(), None)
            name = tname(res["table"])
            df.to_sql(name, con, index=False, if_exists="replace")
            counts[name] = len(df)
            names.append((res["label"], name))
            idx_cols = [c for c in df.columns if (res["roles"].get(c) in ("id", "dimension") or c == res.get("label_col")) and df[c].nunique() <= 50000][:6]
            for i, c in enumerate(idx_cols, 1):
                con.execute(f"CREATE INDEX IF NOT EXISTS {q('idx_' + name + '_' + str(i))} ON {q(name)}({q(c)})")
            if res.get("excluded") is not None and len(res["excluded"]):
                res["excluded"].astype(str).to_sql(tname("_excluded_rows_" + name), con, index=False, if_exists="replace")
        if meaning_df is not None and len(meaning_df):
            meaning_df.to_sql("_column_meaning", con, index=False, if_exists="replace")
        if checks_df is not None and len(checks_df):
            checks_df.to_sql("_checks", con, index=False, if_exists="replace")
        if rels:
            pd.DataFrame([{"many_table": next(n for l, n in names if l == results[r["from_idx"]]["label"]), "many_column": r["from_col"],
                           "one_table": next(n for l, n in names if l == results[r["to_idx"]]["label"]), "one_column": r["to_col"],
                           "match_pct": r["match_pct"]} for r in rels]).to_sql("_relationships", con, index=False, if_exists="replace")
        pd.DataFrame([{"project": stem, "source_file": str(src_file), "created": datetime.now().strftime("%Y-%m-%d %H:%M:%S")}]).to_sql(
            "_project_info", con, index=False, if_exists="replace")
        con.commit()
        for name, n in counts.items():   # verify what was written
            got = con.execute(f"SELECT COUNT(*) FROM {q(name)}").fetchone()[0]
            if got != n:
                raise RuntimeError(f"SQLite check failed for table {name}: {got} rows instead of {n}")
    finally:
        con.close()
    return db, counts


def write_outputs(results, rels, out_dir, stem, src_note, src_file):
    multi = len(results) > 1
    used_tables = set()
    targets = {r["to_idx"] for r in rels}
    any_time = False
    out_dir.mkdir(parents=True, exist_ok=True)
    used_tabs = set()

    def tab(prefix, base):
        name, k = (prefix + base)[:31], 2
        while name.lower() in used_tabs:
            suf = f"_{k}"
            name = (prefix + base)[:31 - len(suf)] + suf
            k += 1
        used_tabs.add(name.lower())
        return name

    # clean CSV per sheet + prepare data
    sheets_meta, index_rows = [], []
    for k, res in enumerate(results, 1):
        df, info, roles, R, derived = res["df"], res["info"], res["roles"], res["R"], res["derived"]
        for c in df.columns:  # whole-number columns are saved as whole numbers (1000, not 1000.0)
            if info[c]["type"] == "number" and not info[c].get("percent"):
                s = df[c].dropna()
                if len(s) and (s == s.round()).all():
                    df[c] = df[c].round().astype("Int64")
        res["code"] = f"S{k}" if multi else ""
        res["table"] = table_name(res["label"], used_tables)
        res["kind"] = "snapshot" if res["snap"] else ("master" if (k - 1) in targets else "records")
        for c in df.columns:
            if info[c]["type"] == "date" and pd.api.types.is_datetime64_any_dtype(df[c]):
                s_ = df[c].dropna()
                info[c]["has_time"] = bool(len(s_) and ((s_.dt.hour != 0) | (s_.dt.minute != 0) | (s_.dt.second != 0)).any())
                any_time = any_time or info[c]["has_time"]
        clean_csv = out_dir / (f"S{k}_{slug(res['label'])}_clean.csv" if multi else f"{stem}_clean.csv")
        out_csv = df.copy()
        for c in out_csv.columns:
            if info[c].get("has_time"):
                out_csv[c] = out_csv[c].dt.strftime("%Y-%m-%d %H:%M:%S")
        out_csv.to_csv(clean_csv, index=False, encoding="utf-8-sig", date_format="%Y-%m-%d")
        res["clean_csv"] = clean_csv

        cols_meta = []
        for c in df.columns:
            t = info[c]["type"]
            if t == "number":
                s = df[c].dropna()
                if len(s) and (s == s.round()).all():
                    t = "integer"
            cols_meta.append({
                "name": c, "type": t, "role": roles[c], "derived": bool(info[c].get("derived", False)),
                "percent": bool(info[c].get("percent", False)), "has_time": bool(info[c].get("has_time", False)),
                "unique": int(df[c].nunique()),
                "missing_pct": round(float(df[c].isna().mean() * 100), 2),
                "agg": agg_for(c, info) if roles[c] == "measure" else None,
                "kind": info[c].get("kind"), "direction": info[c].get("direction")})
        title = (stem.replace("_", " ").title() + " - " + str(res["label"])) if multi else stem.replace("_", " ").title()
        sheets_meta.append({
            "sheet_name": res["label"], "code": res["code"], "table": res["table"], "kind": res["kind"],
            "label_col": res["label_col"], "hidden_columns": res["hidden"],
            "snapshot": ({**{k_: res["snap"][k_] for k_ in ("key", "time", "time_src", "bucketed", "cumulative", "levels", "delta", "n_times")},
                          "summary": {k_: v_ for k_, v_ in res["snap_summary"].items() if k_ != "findings"},
                          "findings": res["snap_summary"]["findings"]} if res["snap"] else None),
            "title": title, "source_note": src_note,
            "clean_csv": str(clean_csv.resolve()), "rows": int(len(df)), "quality_score": R["quality_score"],
            "primary_measure": R["primary_measure"], "measures": R["measures"], "primary_date": R["primary_date"],
            "dates": R["dates"], "dimensions": R["dims"], "derived_columns": derived, "hierarchies": R["hierarchies"],
            "columns": cols_meta, "top_insights": plain_insights(R["insights"]).head(8).to_dict("records"),
            "semantic_checks": list(res.get("notes") or []),
            "excluded_rows": int(len(res["excluded"])) if res.get("excluded") is not None else 0})
        index_rows.append({"Code": f"S{k}", "Sheet": res["label"], "Rows": len(df), "Columns": df.shape[1],
                           "Quality score": R["quality_score"], "Main number": R["primary_measure"] or "-",
                           "Main date": R["primary_date"] or "-", "Clean CSV": clean_csv.name})

    # --- the ONE analysis workbook: 3-5 sheets, live formulas (see Excel_Report.py) ---
    xlsx = out_dir / f"{stem}_analysis.xlsx"
    meaning_rows, check_rows = [], []
    for res in results:
        prof = (res.get("profile") or {}).get("columns", {})
        for c, r in prof.items():
            if c not in res["df"].columns:
                continue
            is_m = res["roles"].get(c) == "measure"
            meaning_rows.append({**({"Sheet": res["label"]} if multi else {}), "Column": c,
                                 "What it is": SE.PLAIN.get(r["kind"], r["kind"]), "Sure %": int(round(r["confidence"] * 100)),
                                 "How it is combined": agg_for(c, res["info"]) if is_m else "not combined (text / code / category / date)",
                                 "Allowed": ", ".join(r["agg_allowed"]), "High value is": (res["info"][c].get("direction") or "-").replace("_", " "),
                                 "Note": r["note"]})
        for w in res.get("notes") or []:
            check_rows.append({**({"Sheet": res["label"]} if multi else {}), "Check": w})
    meaning_df = pd.DataFrame(meaning_rows) if meaning_rows else None
    checks_df = pd.DataFrame(check_rows) if check_rows else None

    plain = SE.PLAIN if SE else None
    try:
        import Excel_Report as ER
        data_sheets, problems = ER.build_workbook(results, rels, xlsx, stem, Path(src_file).name, agg_for, plain)
        _excel_finish(xlsx)
        print(f"  Excel report    : {xlsx.name}  ({len(data_sheets) + 2} sheets: " + ", ".join(["Executive_&_Model"] + list(data_sheets) + ["Audit_&_Schema"]) + ")")
        if len(data_sheets) < len(results):
            print(f"  ({len(results) - len(data_sheets)} table(s) are not in the workbook to keep it compact and fast (small or very large, over {ER.INLINE_MAX_ROWS:,} rows): "
                  "they are in the CSV files and the SQLite database; large tables still get their KPIs and driver summaries as values)")
        if problems:
            print(f"  WARNING: these functions may show #NAME? in old Excel versions: {', '.join(problems)}")
    except Exception as e:  # noqa: BLE001  (the CSV, JSON and SQLite outputs are still written, Step 3 does not need the workbook)
        print(f"  (the Excel report could not be written: {type(e).__name__}: {e})")

    meta = {"project": stem, "source_file": str(src_file), "created": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "sheets": sheets_meta,
            "relationships": [{"from_table": results[r["from_idx"]]["table"], "from_col": r["from_col"],
                               "to_table": results[r["to_idx"]]["table"], "to_col": r["to_col"],
                               "match_pct": r["match_pct"], "covers_pct": r["covers_pct"]} for r in rels]}
    meta_path = out_dir / f"{stem}_meta.json"
    meta_path.write_text(json.dumps(meta, ensure_ascii=False, indent=2, default=str), encoding="utf-8")
    db_path, db_counts = write_sqlite(results, rels, out_dir, stem, src_file, meaning_df, checks_df)
    print(f"  SQLite database : {db_path.name}  ({len(db_counts)} table(s), " + ", ".join(f"{n}: {c:,} rows" for n, c in list(db_counts.items())[:4]) + ")")
    return xlsx, [r["clean_csv"] for r in results], meta_path, db_path


# ============================================================================
def sem_notes(u):
    """The 'double-check' lines of one sheet (table-level checks + warnings of single columns)."""
    prof = u.get("profile")
    if not prof:
        return []
    out = list(prof["checks"]["warnings"])
    for c, r in prof["columns"].items():
        out += [f"'{c}': {w}" for w in r["warnings"] if w.startswith("CHECK") and not any(f"'{c}'" in x for x in out)]
    return out


def ask_kind(u, c, r):
    """Ask what ONE unclear column is. The answer is remembered for next time (learned_types.json)."""
    ex = ", ".join(SE.examples(u["pre"][c]))
    print(f"\n  Column '{c}'   (examples: {ex})")
    print(f"  My guess: {SE.PLAIN.get(r['kind'], r['kind'])}   (sure: {r['confidence'] * 100:.0f}%)")
    for w in r["warnings"]:
        print("    ! " + w)
    k = ask_number(f"What is '{c}'?", [f"My guess is right: {SE.PLAIN.get(r['kind'], r['kind'])}"] + [lab for lab, _ in SE.KIND_MENU])
    kind = r["kind"] if k == 1 else SE.KIND_MENU[k - 2][1]
    u["kinds_over"][c] = kind
    SE.remember(c, kind)


def ask_direction(u, c):
    a = ask_number(f"In '{c}', is a HIGH value good or bad?",
                   ["High is BAD (risk, errors, cost, delay)", "High is GOOD (quality, rating, performance)", "Not sure - skip"])
    if a < 3:
        d = "high_is_bad" if a == 1 else "high_is_good"
        u["direction"][c] = d
        SE.remember(c, direction=d)


def sem_understand(u):
    """Meaning engine on the raw table: ask about unclear columns, offer to remove TOTAL rows. Nothing is calculated yet."""
    label = u["label"]
    prof = SE.profile_dataframe(u["pre"], u["kinds_over"])
    unclear = [c for c, r in prof["columns"].items() if r["needs_confirmation"] and r["kind"] != "date" and c not in u["kinds_over"]]
    if unclear:
        print(f"\n  {len(unclear)} column(s) in '{label}' are not clear. A wrong guess here would give wrong totals:")
        for c in unclear:
            r = prof["columns"][c]
            print(f"     - {c}: looks like {SE.PLAIN.get(r['kind'], r['kind'])} ({r['confidence'] * 100:.0f}% sure)")
        if ask_number("What do you want to do?", ["Ask me about each one (recommended)",
                                                 "Use my safe guesses (unclear numbers are averaged, never added up)"]) == 1:
            for c in unclear:
                ask_kind(u, c, prof["columns"][c])
            prof = SE.profile_dataframe(u["pre"], u["kinds_over"])
    for c, r in prof["columns"].items():
        if r.get("ask_direction") and not r.get("direction") and c not in u["direction"]:
            ask_direction(u, c)
    tr = prof["checks"]["total_rows"]
    if tr:
        print(f"\n  '{label}' has {len(tr)} TOTAL row(s) inside the data:")
        for t in tr:
            print(f"     - row {t['row']}: '{t['label']}'" + (f"   (equals the sum of: {', '.join(t['matches_sum_of'])})" if t["matches_sum_of"] else ""))
        if ask_number("Remove them from the analysis? (otherwise every total is counted twice)",
                      ["Yes, remove them (recommended) - they are kept in the 'Excluded_Rows' sheet", "No, keep them"]) == 1:
            idx = [t["row"] for t in tr]
            u["excluded"] = u["pre"].loc[idx].copy()
            u["pre"] = u["pre"].drop(index=idx).reset_index(drop=True)
            u["log0"].append(("Rows removed", "-", f"Removed {len(idx)} TOTAL row(s) (kept in Excluded_Rows)", len(idx)))
            prof = SE.profile_dataframe(u["pre"], u["kinds_over"])
    u["profile"] = prof
    u["kinds"] = {c: r["kind"] for c, r in prof["columns"].items()}


def apply_semantics(u):
    """After cleaning: roles and the allowed way of combining numbers come from the meaning engine; add converted copies."""
    prof = u.get("profile")
    if not (SE and prof):
        return
    df, info, roles, log = u["df"], u["info"], u["roles"], u["log"]
    for c in list(df.columns):
        r = prof["columns"].get(c)
        if not r or c not in info:
            if c in info and str(c).endswith(" (note)") and roles.get(c) in ("measure", "id"):
                roles[c] = "text"
            continue
        k = r["kind"]
        new_role = SE.kind_role(k, roles.get(c), int(df[c].nunique(dropna=True)), len(df))
        if new_role == "measure" and info[c]["type"] != "number":
            new_role = None
        if new_role == "date" and info[c]["type"] != "date":
            new_role = None
        if new_role in ("id", "dimension", "text") and info[c]["type"] == "number" and k in ("identifier",):
            new_role = None
        if new_role:
            roles[c] = new_role
        info[c]["kind"] = k
        d = u["direction"].get(c) or r.get("direction")
        if d:
            info[c]["direction"] = d
        if roles.get(c) == "measure":
            info[c]["agg"] = SE.agg_word(k)
    for name, ser, note in SE.derived_columns(df, prof):
        df[name] = ser
        is_num = pd.api.types.is_numeric_dtype(ser)
        info[name] = {"type": "number" if is_num else "text", "percent": False, "derived": True, "kind": "derived", "agg": "median"}
        roles[name] = "text"
        log.append(("Derived", name, "New column: " + note + " (original column unchanged)", int(ser.notna().sum())))


def build_sheet(u):
    """Clean the (already understood) raw table and work out roles + snapshot. Can be repeated after the user changes a meaning."""
    log = list(u["log0"])
    notes_cols = {c for c, r in (u.get("profile") or {"columns": {}})["columns"].items() if r.get("has_notes")} if SE else set()
    df, info = clean_dataframe(u["pre"].copy(), log, u.get("kinds") if SE else None, notes_cols)
    df = fix_serial_dates(df, info, log).reset_index(drop=True)
    roles = assign_roles(df, info)
    u.update(df=df, info=info, roles=roles, log=log, snap=None)
    apply_semantics(u)
    set_snapshot(u, *detect_snapshot(u["df"], u["info"], u["roles"]))


def understand_sheet(label, raw, pos, total):
    """PART A of the work on one sheet: work out what every column MEANS, clean it, work out WHAT the sheet is (no analysis yet)."""
    print(f"\n########## Sheet {pos} of {total}: '{label}' ##########")
    log = []
    df = detect_header_and_trim(raw, log)
    if len(df) == 0 or df.shape[1] == 0:
        raise ValueError("the sheet has a header but no data rows")
    df = maybe_unpivot(df, log, True)
    u = {"label": label, "pre": df, "log0": log, "kinds_over": {}, "direction": {}, "excluded": None, "profile": None, "kinds": None,
         "pm_over": None, "date_over": None, "hidden": []}
    hint = df.attrs.get("unpivot_value_kind")
    if hint and hint[0] in df.columns:           # inherited from the period columns: do not ask the user about 'Value' again
        u["kinds_over"][hint[0]] = hint[1]
    if SE:
        print(f"Understanding what every column MEANS before any calculation ({len(df):,} rows x {df.shape[1]} columns)...")
        sem_understand(u)
    elif pos == 1:
        print(f"  (Semantic_Engine.py could not be loaded: {SE_ERROR}. Using the basic understanding only.)")
    print("Cleaning safely and detecting column types...")
    build_sheet(u)
    return u


def set_snapshot(u, snap, why):
    """Attach (or remove) the snapshot understanding of a sheet and find the name column."""
    df, info, roles = u["df"], u["info"], u["roles"]
    old = u.get("snap")
    if old and old["time"] != old["time_src"] and old["time"] in df.columns:  # drop the derived column of a previous guess
        df.drop(columns=[old["time"]], inplace=True)
        info.pop(old["time"], None)
        roles.pop(old["time"], None)
    u["snap"], u["snap_why"] = snap, why
    if snap:
        apply_snapshot_time(df, info, roles, snap)
        u["date_over"] = snap["time"]
        print(f"  -> SNAPSHOT LOG: '{snap['key']}' items captured {snap['n_times']} times (column '{snap['time_src']}'). "
              "Totals will count every item ONCE, with its newest value.")
    else:
        u["date_over"] = None
        print(f"  -> normal records (rows are added up). Snapshot check: {why}.")
    u["label_col"] = detect_label(df, info, roles, snap)
    if u["label_col"]:
        print(f"  -> name column: '{u['label_col']}' (used to name things in charts)")


def sheet_facts(u):
    df, roles, info = u["df"], u["roles"], u["info"]
    measures = rank_measures(df, roles, info)
    dates = [c for c in df.columns if roles.get(c) == "date"]
    pm = u["pm_over"] or (measures[0] if measures else None)
    pdt = u["date_over"] or (max(dates, key=lambda c: df[c].notna().sum()) if dates else None)
    return measures, dates, pm, pdt


def print_understanding(us, rels):
    banner("WHAT I UNDERSTOOD ABOUT YOUR DATA")
    for i, u in enumerate(us, 1):
        measures, dates, pm, pdt = sheet_facts(u)
        s = u["snap"]
        print(f"\n  [{i}] Sheet '{u['label']}'  ({len(u['df']):,} rows)")
        if s:
            print(f"      Kind        : SNAPSHOT LOG - every '{s['key']}' item is recorded again at each of {s['n_times']} snapshots")
            print("      Totals      : each item counted ONCE with its newest value (rows are never added over time)")
            print(f"      Capture time: {s['time_src']}" + ("  (rows grouped into capture runs)" if s["bucketed"] else ""))
            if s["cumulative"]:
                print(f"      Running totals: {', '.join(s['cumulative'])}  (growth = what was gained between snapshots)")
        else:
            print("      Kind        : normal records (every row is a separate record, totals add up)")
        print(f"      Main number : {pm or '-'}")
        print(f"      Main date   : {pdt or '-'}")
        if u["label_col"]:
            print(f"      Names       : {u['label_col']}  (shown in charts instead of codes)")
        if u["hidden"]:
            print(f"      Hidden      : {', '.join(u['hidden'])}  (kept in the data, not shown in the dashboard)")
        if SE and u.get("profile"):
            ms = [c for c in u["df"].columns if u["roles"].get(c) == "measure" and not u["info"][c].get("derived")]
            added = [c for c in ms if agg_for(c, u["info"]) == "sum"]
            other = [f"{c} ({'average' if agg_for(c, u['info']) == 'mean' else agg_for(c, u['info'])})" for c in ms if agg_for(c, u["info"]) != "sum"]
            codes = [c for c, r in u["profile"]["columns"].items() if r["kind"] == "identifier"]
            if added:
                print(f"      Added up    : {', '.join(added)}")
            if other:
                print(f"      NOT added up: {', '.join(other)}")
            if codes:
                print(f"      Codes (text): {', '.join(codes[:8])}{' ...' if len(codes) > 8 else ''}  (kept exactly as written)")
            if u.get("excluded") is not None:
                print(f"      Removed     : {len(u['excluded'])} TOTAL row(s) (kept in the Excluded_Rows sheet)")
            for w in sem_notes(u)[:10]:
                print("      ! " + w)
            if len(sem_notes(u)) > 10:
                print(f"      ... and {len(sem_notes(u)) - 10} more check(s) in the report (sheet 'Checks')")
    for r in rels:
        print(f"\n  LINK: {us[r['from_idx']]['label']}.{r['from_col']}  ->  {us[r['to_idx']]['label']}.{r['to_col']}"
              f"   ({r['match_pct']}% of the values match)")
    if len(us) > 1 and not rels:
        print("\n  No link between the sheets was found.")


def pick_column(question, cols):
    return cols[ask_number(question, cols) - 1]


def fix_menu(us):
    """Let the user correct what was understood - plain language, numbers only."""
    while True:
        if len(us) > 1:
            k = ask_number("Which sheet do you want to fix?", [u["label"] for u in us] + ["Nothing more - go back"])
            if k > len(us):
                return
            u = us[k - 1]
        else:
            u = us[0]
        measures, dates, pm, pdt = sheet_facts(u)
        df, roles, info = u["df"], u["roles"], u["info"]
        what = ask_number(f"What is wrong in '{u['label']}'?", [
            "The MAIN NUMBER is wrong (the number that matters most)",
            "The MAIN DATE is wrong",
            "It IS a snapshot log (the same items are recorded again and again over time)",
            "It is NOT a snapshot log (every row is a separate record)",
            "Choose which column NAMES each item (shown in charts instead of the code)",
            "HIDE columns I do not want in the dashboard (or show them again)"] +
            (["A column was understood WRONGLY (tell me what it really is)"] if SE else []) + [
            "Nothing - go back"])
        if what == 1 and measures:
            u["pm_over"] = pick_column("Which column is the main number?", measures)
        elif what == 2 and dates:
            u["date_over"] = pick_column("Which column is the main date?", [c for c in dates if c in df.columns])
        elif what == 3:
            if not dates:
                print("  This sheet has no date column, so it cannot be a snapshot log.")
            else:
                T = pick_column("Which column says WHEN each row was captured?", dates)
                keyc = [c for c in df.columns if roles.get(c) in ("id", "dimension", "text") and c != T]
                if keyc:
                    K = pick_column("Which column says WHICH ITEM the row is about (code, name, id)?", keyc)
                    snap, why = make_snapshot(df, info, roles, K, T, strict=False)
                    set_snapshot(u, snap, why)
        elif what == 4:
            set_snapshot(u, None, "you said it is not a snapshot log")
        elif what == 5:
            cand = [c for c in df.columns if roles.get(c) not in ("measure", "date")]
            k2 = ask_number("Which column holds the NAME to show for each item?", cand + ["None (show codes)"])
            u["label_col"] = cand[k2 - 1] if k2 <= len(cand) else None
        elif what == 6:
            while True:
                k2 = ask_number("Pick a column to hide / show again (hidden columns stay in the data):",
                                [f"{c}{'   [HIDDEN]' if c in u['hidden'] else ''}" for c in df.columns] + ["Done"])
                if k2 > len(df.columns):
                    break
                c = df.columns[k2 - 1]
                u["hidden"] = [x for x in u["hidden"] if x != c] if c in u["hidden"] else u["hidden"] + [c]
        elif what == 7 and SE:
            c = pick_column("Which column is wrong?", list(u["pre"].columns))
            k = ask_number(f"What is '{c}' really?", [lab for lab, _ in SE.KIND_MENU])
            u["kinds_over"][c] = SE.KIND_MENU[k - 1][1]
            SE.remember(c, SE.KIND_MENU[k - 1][1])
            u["profile"] = SE.profile_dataframe(u["pre"], u["kinds_over"])
            u["kinds"] = {cc: r["kind"] for cc, r in u["profile"]["columns"].items()}
            keep = (u["pm_over"], list(u["hidden"]))
            build_sheet(u)
            u["pm_over"], u["hidden"] = keep[0], [h for h in keep[1] if h in u["df"].columns]
        if len(us) == 1:
            return


def analyze_sheet(u):
    """PART B: the full analysis of one sheet."""
    label, df, info, roles, log, snap = u["label"], u["df"], u["info"], u["roles"], u["log"], u["snap"]
    print(f"\nAnalyzing sheet '{label}'...")
    R = analyze(df, info, roles, log, u["pm_over"], u["date_over"])
    summ = None
    if snap:
        summ = snapshot_patch(R, df, info, roles, log, snap)
        df = add_snapshot_deltas(df, info, roles, snap, log)
    df, derived = add_date_parts(df, R["primary_date"], info, roles, log)
    return {"label": label, "df": df, "info": info, "roles": roles, "R": R, "log": log, "derived": derived,
            "snap": snap, "snap_summary": summ, "snap_why": u.get("snap_why"), "label_col": u["label_col"], "hidden": u["hidden"],
            "profile": u.get("profile"), "excluded": u.get("excluded"), "notes": sem_notes(u)}


def main():
    ensure_folders()
    banner(f"STEP 2 of 3  -  SMART ANALYZE        (v{VERSION})")
    print(f"Workspace: {ROOT}")
    path, project = choose_input()
    if project.endswith("_ready"):
        project = project[:-6]
    out_dir = PROJECTS / project / STEP_DIR[2]
    print(f"\nInput file     : {path}")
    print(f"Project folder : {rel(PROJECTS / project)}")
    print(f"Step 2 output  : {rel(out_dir)}")

    print("\nReading the file...")
    sheets = read_all(path)
    names = [n for n, _ in sheets]
    print(f"Found {len(sheets)} sheet(s): " + ", ".join(f"'{n}'" for n in names[:12]) + (" ..." if len(names) > 12 else ""))
    if len(sheets) > 1:
        print("ALL of them will be analyzed.")
    us, skipped = [], []
    for i, (label, raw) in enumerate(sheets, 1):
        try:
            us.append(understand_sheet(label, raw, i, len(sheets)))
        except Exception as e:  # noqa: BLE001
            skipped.append((label, str(e)))
            print(f"  Sheet '{label}' was skipped: {e}")
    if not us:
        sys.exit("No sheet had usable data.")
    rels = link_sheets(us) if len(us) > 1 else []
    while True:
        print_understanding(us, rels)
        if ask_number("Is this what your data is about?", ["Yes, continue (recommended)", "No, I want to fix something"]) == 1:
            break
        fix_menu(us)
        rels = link_sheets(us) if len(us) > 1 else []
    results, kept = [], []
    for i, u in enumerate(us):
        try:
            results.append(analyze_sheet(u))
            kept.append(i)
        except Exception as e:  # noqa: BLE001
            skipped.append((u["label"], str(e)))
            print(f"  Sheet '{u['label']}' was skipped: {e}")
    if not results:
        sys.exit("No sheet could be analyzed.")
    remap = {old: new for new, old in enumerate(kept)}
    rels = [dict(r, from_idx=remap[r["from_idx"]], to_idx=remap[r["to_idx"]]) for r in rels
            if r["from_idx"] in remap and r["to_idx"] in remap]

    print("\nWriting the report...")
    xlsx, csvs, meta, db = write_outputs(results, rels, out_dir, project, "all sheets" if len(sheets) > 1 else f"sheet '{names[0]}'", path)

    banner("TOP FINDINGS")
    top_n = 10 if len(results) == 1 else 4
    for res in results:
        if len(results) > 1:
            print(f"--- Sheet '{res['label']}' ---")
        for _, r in res["R"]["insights"].head(top_n).iterrows():
            print(f" [{r['Priority']}] {r['Category']}: {r['Insight']}\n")

    log_step(project, 2, [f"input : {path}", f"sheets analyzed: {len(results)} of {len(sheets)}", f"output: {meta}"])
    banner("STEP 2 DONE")
    print(f"  Sheets analyzed : {len(results)} of {len(sheets)}")
    for label, why in skipped:
        print(f"  Skipped         : '{label}' ({why})")
    print(f"  Step 2 output   : {out_dir}")
    print(f"  Report (Excel)  : {xlsx.name}")
    print(f"  Database (SQL)  : {db.name}   <- open with DB Browser for SQLite, or Python's sqlite3, or Power BI (SQLite ODBC)")
    print(f"  Clean CSV files : " + ", ".join(p.name for p in csvs))
    print(f"\n  >>> FILE FOR STEP 3 : {meta}")
    print("  Next: run   py Step3_PowerBI.py   (it will offer this project by name)")


if __name__ == "__main__":
    main()
