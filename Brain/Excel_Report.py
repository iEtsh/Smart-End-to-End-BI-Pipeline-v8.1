#!/usr/bin/env python3
"""
Excel_Report.py - builds the COMPACT analysis workbook of Step 2  (<project>_analysis.xlsx).

Never more than 5 sheets:
    1) Executive_&_Model   short takeaways, the data model (tables / keys / links), LIVE-formula KPIs, driver summaries
    2) <one sheet per table> (at most 3, the most useful ones)  clean data + helper columns written as live formulas
    3) Audit_&_Schema      ONE compact reference table: column meaning, aggregation rule, quality checks, cleaning log

Everything on the first sheet is a real Excel formula that points at the data sheets (SUMIFS / COUNTIFS / AVERAGEIF(S) /
INDEX-MATCH / IFERROR ...), so the numbers update when the data changes.  Only functions that exist in every Excel
version are used (no _xlfn. prefix, no #NAME? in older Excel).

Generic: no column name, sheet name or business rule is written in this file - everything comes from the analysis results.
"""
import math
import re
from datetime import datetime

import numpy as np
import pandas as pd
from openpyxl import Workbook
from openpyxl.formatting.rule import CellIsRule, ColorScaleRule, DataBarRule, FormulaRule
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import FORMULAE
from openpyxl.utils import get_column_letter as CL
from openpyxl.worksheet.formula import ArrayFormula

EXEC_TAB = "Executive_&_Model"
AUDIT_TAB = "Audit_&_Schema"
MAX_DATA_SHEETS = 3
INLINE_MAX_ROWS = 25_000          # bigger tables are NOT copied into the workbook (speed): their numbers are written as values
FORMULA_ISLATEST_LIMIT = 20000      # above this many rows Is_Latest uses the (fast) 'row below' rule on the sorted data
NAVY, SOFT, GREY, AMBER = "1F3A5F", "E8EEF7", "F3F5F9", "FFF3CD"
F_BASE = Font(name="Arial", size=10)
F_BOLD = Font(name="Arial", size=10, bold=True)
F_HDR = Font(name="Arial", size=10, bold=True, color="FFFFFF")
F_TITLE = Font(name="Arial", size=16, bold=True, color=NAVY)
F_SUB = Font(name="Arial", size=9, color="64748B")
F_SECTION = Font(name="Arial", size=11, bold=True, color="FFFFFF")
FILL_NAVY = PatternFill("solid", fgColor=NAVY)
FILL_SOFT = PatternFill("solid", fgColor=SOFT)
FILL_AMBER = PatternFill("solid", fgColor=AMBER)
ILLEGAL = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")
AGG_WORD = {"sum": "total", "mean": "average", "median": "median", "min": "lowest", "max": "highest"}
JARGON = re.compile(r"skew|z-?score|iqr|fence|pearson|spearman|\bR2\b|std\b|\bCV\b|percentile|kurtosis|p-?value", re.I)


# ----------------------------------------------------------------------------
# small helpers
# ----------------------------------------------------------------------------
def q(name):
    """Sheet name as it must be written inside a formula."""
    return "'" + str(name).replace("'", "''") + "'"


def tab_name(label, used):
    base = re.sub(r"[\[\]:*?/\\]", "_", str(label)).strip().strip("'")[:31] or "Data"
    name, k = base, 2
    while name.lower() in used:
        suf = f"_{k}"
        name, k = base[:31 - len(suf)] + suf, k + 1
    used.add(name.lower())
    return name


def clean_text(v):
    return ILLEGAL.sub("", v) if isinstance(v, str) else v


def pyval(v):
    """pandas / numpy value -> a plain python value openpyxl can store (None for every kind of 'missing')."""
    if v is None or v is pd.NaT or v is pd.NA:
        return None
    if isinstance(v, (float, np.floating)):
        return None if math.isnan(v) else float(v)
    if isinstance(v, (np.integer,)):
        return int(v)
    if isinstance(v, (np.bool_,)):
        return bool(v)
    if isinstance(v, pd.Timestamp):
        return None if pd.isna(v) else v.to_pydatetime().replace(tzinfo=None)
    if isinstance(v, str):
        return clean_text(v)
    try:
        if pd.isna(v):
            return None
    except (TypeError, ValueError):
        pass
    return v


def short_num(x, pct=False):
    if x is None or (isinstance(x, float) and math.isnan(x)):
        return "-"
    if pct:
        return f"{x * 100:.1f}%"
    a = abs(x)
    if a >= 1e9:
        return f"{x / 1e9:.1f}B"
    if a >= 1e6:
        return f"{x / 1e6:.1f}M"
    if a >= 1e4:
        return f"{x / 1e3:.1f}K"
    return f"{x:,.0f}" if float(x).is_integer() or a >= 100 else f"{x:,.2f}"


def crit_ok(v):
    """A category value that can safely be used as a COUNTIFS / SUMIFS criterion
    (no leading = < > and no wildcard characters, which Excel would read as operators)."""
    if isinstance(v, str):
        return bool(v.strip()) and not v.lstrip().startswith(("=", "<", ">", "'")) and not re.search(r"[*?~]", v)
    return True


class Sheet:
    """What the other sheets need to know about one data sheet (names, column letters, ranges)."""

    def __init__(self, res, name):
        self.res, self.name = res, name
        self.letters, self.latest, self.gained, self.dupflag, self.lookups = {}, None, {}, None, []
        self.n, self.base_cols, self.df = 0, [], None
        self.inline = True                      # False: the raw rows are not in the workbook, summaries are static values

    def rng(self, col_or_letter):
        L = self.letters.get(col_or_letter, col_or_letter)
        return f"{q(self.name)}!${L}$2:${L}${self.n + 1}"


# ----------------------------------------------------------------------------
# which tables go into the workbook (at most MAX_DATA_SHEETS)
# ----------------------------------------------------------------------------
def table_score(res):
    df, R = res["df"], res["R"]
    nm = len(R.get("measures") or [])
    return (1000 if (nm and len(df) >= 8) else 0) + 60 * min(nm, 6) + 10 * math.log10(len(df) + 1) \
        + (30 if R.get("primary_date") else 0) + (25 if res.get("snap") else 0)


def choose_sheets(results, rels):
    order = sorted(range(len(results)), key=lambda i: -table_score(results[i]))
    chosen = order[:MAX_DATA_SHEETS]
    for r in rels:                       # a linked table that gives NAMES to the codes of a chosen table is worth a slot
        a, b = r["from_idx"], r["to_idx"]
        if a in chosen and b not in chosen and results[b].get("label_col") and len(chosen) >= MAX_DATA_SHEETS:
            drop = min((i for i in chosen if i not in (a,)), key=lambda i: table_score(results[i]), default=None)
            if drop is not None and drop != a and not any(x["to_idx"] == drop and x["from_idx"] in chosen for x in rels):
                chosen[chosen.index(drop)] = b
    return sorted(set(chosen))


# ----------------------------------------------------------------------------
# data sheets
# ----------------------------------------------------------------------------
def prepare_sheet(res, name, agg_for):
    """The data frame of the sheet (sorted for snapshots, helper columns removed) + the plan of helper columns."""
    sh = Sheet(res, name)
    df, snap = res["df"].copy(), res.get("snap")
    drop = set(res.get("derived") or [])
    if snap:
        drop |= set((snap.get("delta") or {}).values())
    df = df[[c for c in df.columns if c not in drop]]
    for c in df.columns:
        if pd.api.types.is_datetime64_any_dtype(df[c]) and getattr(df[c].dt, "tz", None) is not None:
            df[c] = df[c].dt.tz_localize(None)
    if snap and snap["key"] in df.columns and snap["time"] in df.columns:
        df = df.sort_values([snap["key"], snap["time"]], kind="mergesort")
    sh.df, sh.n, sh.base_cols = df, len(df), list(df.columns)
    return sh


def plan_columns(sh, shs_by_idx, rels, results):
    """Letters of every column, and the helper columns (lookup names, Is_Latest, Gained, duplicate flag)."""
    res, snap = sh.res, sh.res.get("snap")
    cols = list(sh.base_cols)
    used = {c.lower() for c in cols}

    def uniq(base):
        name, k = base, 2
        while name.lower() in used:
            name, k = f"{base} {k}", k + 1
        used.add(name.lower())
        return name
    idx = results.index(res)
    for r in rels:                                           # many -> one with a human NAME column on the one side
        if r["from_idx"] != idx or r["to_idx"] not in shs_by_idx:
            continue
        one = shs_by_idx[r["to_idx"]]
        lab = one.res.get("label_col")
        if getattr(one, "inline", True) and lab and lab in one.base_cols and r["to_col"] in one.base_cols and r["from_col"] in sh.base_cols and lab != r["to_col"]:
            sh.lookups.append({"name": uniq(lab if lab not in cols else f"{lab} (lookup)"), "one": one, "to_col": r["to_col"],
                               "label": lab, "from_col": r["from_col"], "from_name": one.res["label"]})
            cols.append(sh.lookups[-1]["name"])
    if snap and snap["key"] in sh.base_cols and snap["time"] in sh.base_cols:
        sh.latest = uniq("Is_Latest")
        cols.append(sh.latest)
        for m in snap.get("cumulative") or []:
            if m in sh.base_cols:
                g = uniq(f"{m} (gained)")
                sh.gained[m] = g
                cols.append(g)
    dup = res["R"].get("duplicates")
    if dup is not None and len(dup):
        sh.dupflag = uniq("Is_Duplicate")
        cols.append(sh.dupflag)
    sh.all_cols = cols
    sh.letters = {c: CL(i) for i, c in enumerate(cols, 1)}
    return sh


def outlier_fences(s):
    s = s.dropna()
    if len(s) < 8:
        return None
    q1, q3 = s.quantile(.25), s.quantile(.75)
    iqr = q3 - q1
    if not iqr:
        return None
    lo, hi = q1 - 1.5 * iqr, q3 + 1.5 * iqr
    return (lo, hi) if ((s < lo) | (s > hi)).any() else None


def write_data_sheet(ws, sh, agg_for):
    res, df, snap = sh.res, sh.df, sh.res.get("snap")
    info = res["info"]
    ws._live_formulas = live = set()
    n, ncol = sh.n, len(sh.all_cols)
    ws.append(sh.all_cols)
    base = sh.base_cols
    dup_idx = set()
    if sh.dupflag:
        non_idx = [c for c in res["df"].columns if info[c].get("kind") != "row_index"] or list(res["df"].columns)
        dup_idx = set(res["df"].index[res["df"].duplicated(subset=non_idx, keep="first")])
    index = list(df.index)
    has_time = {c: bool(info[c].get("has_time")) for c in base if info[c]["type"] == "date"}
    vals = {c: df[c].tolist() for c in base}
    L = sh.letters
    for i in range(n):
        r = i + 2
        row = [pyval(vals[c][i]) for c in base]
        ws.append(row)
        for lk in sh.lookups:
            one = lk["one"]
            f = (f'=IFERROR(INDEX({one.rng(lk["label"])},MATCH(${L[lk["from_col"]]}{r},{one.rng(lk["to_col"])},0)),"")')
            c = ws.cell(r, len(base) + 1 + sh.lookups.index(lk))
            c.value = f
            live.add(c.coordinate)
        if sh.latest:
            K, T = L[snap["key"]], L[snap["time"]]
            if n <= FORMULA_ISLATEST_LIMIT:
                f = (f'=IF(OR({K}{r}="",{T}{r}=""),0,IF(COUNTIFS(${K}$2:${K}${n + 1},{K}{r},'
                     f'${T}$2:${T}${n + 1},">"&({T}{r}+0.000000001))=0,1,0))')
            else:
                f = f"=IF({K}{r}<>{K}{r + 1},1,0)"          # data is sorted by item then time: the last row of an item is the newest
            c = ws[f"{L[sh.latest]}{r}"]
            c.value = f
            live.add(c.coordinate)
            for m, gname in sh.gained.items():
                M = L[m]
                f = f'=IF(AND({K}{r}={K}{r - 1},ISNUMBER({M}{r}),ISNUMBER({M}{r - 1})),{M}{r}-{M}{r - 1},"")'
                c = ws[f"{L[gname]}{r}"]
                c.value = f
                live.add(c.coordinate)
        if sh.dupflag:
            ws[f"{L[sh.dupflag]}{r}"].value = 1 if index[i] in dup_idx else 0
    # ---- look
    for c in ws[1]:
        c.font, c.fill = F_HDR, FILL_NAVY
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[1].height = 30
    ws.freeze_panes = "A2"
    ws.sheet_view.showGridLines = False
    last = CL(ncol)
    ws.auto_filter.ref = f"A1:{last}{n + 1}"
    for j, name in enumerate(sh.all_cols, 1):
        col = CL(j)
        if name in info:
            t = info[name]["type"]
            if t == "date":
                fmtx = "yyyy-mm-dd hh:mm" if has_time.get(name) else "yyyy-mm-dd"
            elif t == "number" and info[name].get("percent"):
                fmtx = "0.0%"
            elif t == "number" and name in df.columns:
                s = df[name].dropna()
                fmtx = "#,##0" if (len(s) and (s == s.round()).all()) else "#,##0.00"
            else:
                fmtx = None
        else:
            fmtx = None
        if name == sh.latest:
            fmtx = "0"
        if name in sh.gained.values():
            fmtx = "#,##0"
        samp = [len(str(x)) for x in (list(df[name].head(200).dropna().astype(str)) if name in df.columns else [])]
        width = max([len(str(name)) + 2] + [min(x, 40) + 2 for x in samp[:200]]) if samp else max(14, len(str(name)) + 2)
        ws.column_dimensions[col].width = min(max(10, width), 45)
        if fmtx and n <= 200000:
            for rr in range(2, n + 2):
                ws[f"{col}{rr}"].number_format = fmtx
        if name == sh.latest or name in sh.gained.values() or any(name == lk["name"] for lk in sh.lookups):
            ws[f"{col}1"].fill = PatternFill("solid", fgColor="3B6EA8")          # helper columns look different (live formulas)
    # ---- conditional formatting: unusual / repeated values are marked in place
    top = n + 1
    if n >= 8:
        done = 0
        for m in (res["R"].get("measures") or []):
            if m in sh.base_cols and info[m]["type"] == "number" and not (snap and m in (snap.get("cumulative") or [])) and done < 3:
                fe = outlier_fences(df[m])
                if fe:
                    col = L[m]
                    ws.conditional_formatting.add(f"{col}2:{col}{top}", CellIsRule(
                        operator="notBetween", formula=[repr(float(fe[0])), repr(float(fe[1]))],
                        font=Font(color="9C0006"), fill=PatternFill(start_color="F8D7DA", end_color="F8D7DA", fill_type="solid")))
                    done += 1
    if sh.dupflag:
        ws.conditional_formatting.add(f"A2:{last}{top}", FormulaRule(
            formula=[f"${L[sh.dupflag]}2=1"], fill=PatternFill(start_color=AMBER, end_color=AMBER, fill_type="solid")))
    for c in base:
        if info[c]["type"] == "number" and info[c].get("percent") and n >= 3:
            ws.conditional_formatting.add(f"{L[c]}2:{L[c]}{top}", ColorScaleRule(
                start_type="min", start_color="FFFFFF", end_type="max", end_color="63BE7B"))
            break
    if sh.latest:
        ws.conditional_formatting.add(f"{L[sh.latest]}2:{L[sh.latest]}{top}", CellIsRule(
            operator="equal", formula=["1"], font=Font(bold=True, color=NAVY),
            fill=PatternFill(start_color=SOFT, end_color=SOFT, fill_type="solid")))


# ----------------------------------------------------------------------------
# Executive sheet pieces
# ----------------------------------------------------------------------------
def latest_rows(res):
    df, snap = res["df"], res.get("snap")
    if snap and snap["key"] in df.columns and snap["time"] in df.columns:
        return df.sort_values(snap["time"]).groupby(snap["key"], sort=False).tail(1)
    return df


def agg_formula(sh, m, agg):
    """(formula text, is_array) for the total / average / median ... of column m. Snapshot sheets count each item ONCE (Is_Latest = 1)."""
    M = sh.rng(m)
    if sh.latest:
        LR = sh.rng(sh.latest)
        if agg == "sum":
            return f"=SUMIFS({M},{LR},1)", False
        if agg == "mean":
            return f"=IFERROR(AVERAGEIF({LR},1,{M}),0)", False
        fn = {"median": "MEDIAN", "min": "MIN", "max": "MAX"}[agg]
        return f"=IFERROR({fn}(IF({LR}=1,IF(ISNUMBER({M}),{M}))),0)", True
    if agg == "sum":
        return f"=SUM({M})", False
    fn = {"mean": "AVERAGE", "median": "MEDIAN", "min": "MIN", "max": "MAX"}[agg]
    return f"=IFERROR({fn}({M}),0)", False


def measure_fmt(info, m, df):
    if info[m].get("percent"):
        return "0.0%"
    s = df[m].dropna() if m in df.columns else pd.Series(dtype=float)
    return "#,##0" if (len(s) and (s == s.round()).all()) else "#,##0.00"


def pick_drivers(sh, agg_for, k=2):
    """The strongest 1-2 category columns for the main measure: [(dim, [(category, value)...], n_unique, eta)]."""
    res = sh.res
    R, info = res["R"], res["info"]
    d = latest_rows(res)
    snap = res.get("snap")
    skip = {snap["key"], snap["time"], snap.get("time_src")} if snap else set()
    skip |= set(res.get("derived") or [])
    dims = [c for c in (R.get("dims") or []) if c in sh.base_cols and c not in skip and 2 <= d[c].nunique() <= 60]
    pm = R.get("primary_measure")
    if pm and pm not in sh.base_cols:
        pm = None
    out = []
    if pm and info[pm]["type"] == "number":
        agg = agg_for(pm, info)
        how = "sum" if agg == "sum" else "mean"
        sc = []
        y = d[pm]
        sst = float(((y - y.mean()) ** 2).sum()) if y.notna().sum() > 2 else 0
        for c in dims[:10]:
            g = d.groupby(c)[pm]
            ssb = float((g.count() * (g.mean() - y.mean()) ** 2).sum())
            sc.append((ssb / sst if sst else 0, c))
        for eta, c in sorted(sc, key=lambda t: -t[0])[:k]:
            g = d.groupby(c)[pm].agg(how).dropna().sort_values(ascending=False)
            cats = [(i, float(v)) for i, v in g.items() if crit_ok(i)][:8]
            if len(cats) >= 2:
                out.append((c, cats, int(d[c].nunique()), eta, pm, how))
    elif dims:
        c = dims[0]
        g = d[c].value_counts()
        cats = [(i, float(v)) for i, v in g.items() if crit_ok(i)][:8]
        if len(cats) >= 2:
            out.append((c, cats, int(d[c].nunique()), 0.0, None, "count"))
    return out


def _pd_agg(series, ag):
    s = pd.to_numeric(series, errors="coerce").dropna()
    if s.empty:
        return 0.0
    return float({"sum": s.sum, "mean": s.mean, "median": s.median, "min": s.min, "max": s.max}[ag]())


def static_kpi_rows(sh, agg_for):
    """Same KPIs as the live ones, as plain values (used when the raw rows are not in the workbook)."""
    res, info, snap, df = sh.res, sh.res["info"], sh.res.get("snap"), sh.df
    d = latest_rows(res)
    rows = []
    if snap and snap["key"] in df.columns:
        rows.append((f"{snap['key']} tracked", int(d[snap["key"]].nunique()), "#,##0", "latest snapshot per item (static value)"))
    else:
        rows.append(("Records", int(len(df)), "#,##0", "all rows (static value)"))
    ms = [m for m in (res["R"].get("measures") or []) if m in sh.base_cols and info[m]["type"] == "number"][:2]
    for m in ms:
        ag = agg_for(m, info)
        rows.append((f"{m} ({AGG_WORD[ag]})", _pd_agg(d[m], ag), measure_fmt(info, m, df),
                     ("latest value per item" if snap else "all rows") + " (static value)"))
    if snap and snap["time"] in df.columns:
        rows.append(("Last snapshot", pd.to_datetime(df[snap["time"]], errors="coerce").max(), "yyyy-mm-dd hh:mm", "newest capture time"))
    rows.append(("Empty cells", float(df.isna().to_numpy().mean()) if df.size else 0.0, "0.0%", "share of empty data cells"))
    return rows[:5]


def static_driver_stats(sh, dim, cats, pm, how):
    """{category text: (records, value)} + (all_records, all_value), taken from the summaries Step 2 already computed (R['by_dim']);
    anything missing there is computed from the table."""
    res = sh.res
    d = latest_rows(res)
    R = res["R"]
    recs = d[dim].map(lambda v: str(pyval(v))).value_counts()
    vals = {}
    bd = (R.get("by_dim") or {}).get(dim)
    if pm and bd is not None and not res.get("snap") and R.get("primary_measure") == pm:
        vcol = f"{'Sum' if how == 'sum' else 'Mean'} of {pm}"
        if vcol in bd.columns:
            for _, row in bd.iterrows():
                vals[str(pyval(row[dim]))] = float(row[vcol])
    if pm:
        miss = [str(pyval(c)) for c, _v in cats if str(pyval(c)) not in vals]
        if miss:
            g = d.assign(_k=d[dim].map(lambda v: str(pyval(v)))).groupby("_k")[pm].agg("sum" if how == "sum" else "mean")
            for k in miss:
                vals[k] = float(g.get(k, 0.0))
    all_val = _pd_agg(d[pm], "sum" if how == "sum" else "mean") if pm else None
    return recs, vals, int(len(d)), all_val


def write_exec(ws, wb, results, rels, shs, order, stem, src_note, agg_for, plain):
    ws._live_formulas = live = set()
    ws.sheet_view.showGridLines = False
    for col, w in zip("ABCDEF", (34, 30, 20, 20, 18, 18)):
        ws.column_dimensions[col].width = w
    r = 1

    def put(row, col, v, font=F_BASE, fill=None, fmt_=None, align=None):
        c = ws.cell(row, col, v)
        c.font = font
        if fill:
            c.fill = fill
        if fmt_:
            c.number_format = fmt_
        if align:
            c.alignment = align
        return c

    def section(row, text):
        for j in range(1, 7):
            ws.cell(row, j).fill = FILL_NAVY
        put(row, 1, text, F_SECTION, FILL_NAVY)

    def header(row, labels):
        for j, t in enumerate(labels, 1):
            put(row, j, t, F_BOLD, FILL_SOFT, align=Alignment(horizontal="left"))

    def formula(row, col, f, fmt_=None, array=False):
        c = ws.cell(row, col)
        if array:
            ref = c.coordinate
            c.value = ArrayFormula(ref, f)
        else:
            c.value = f
        live.add(c.coordinate)
        c.font = F_BASE
        if fmt_:
            c.number_format = fmt_
        return c

    put(r, 1, stem.replace("_", " ").title(), F_TITLE)
    put(r + 1, 1, f"Source: {src_note}  |  created {datetime.now():%Y-%m-%d %H:%M}  |  numbers below are live formulas" + ("  (tables over %s rows: values)" % format(INLINE_MAX_ROWS, ",") if any(not x.inline for x in shs.values()) else ""), F_SUB)
    r = 4
    take_row = r
    section(r, "KEY TAKEAWAYS")
    r += 1
    take_at = r
    r += 5                                              # reserved: filled when the driver numbers are known
    r += 1

    # ---------------- data model
    section(r, "DATA MODEL")
    r += 1
    header(r, ["Table", "Role", "Rows", "Primary key", "Time column", "Name column"])
    r += 1
    role_txt = {"snapshot": "Snapshot Log", "master": "Master Dimension", "records": "Records"}
    for i, res in enumerate(results):
        sn = res.get("snap")
        pk = "-"
        if sn:
            pk = f"{sn['key']} + {sn['time_src']}"
        else:
            tos = [x["to_col"] for x in rels if x["to_idx"] == i]
            if tos:
                pk = tos[0]
            else:
                df = res["df"]
                cand = [c for c in df.columns if res["roles"].get(c) in ("id", "dimension", "text") and df[c].notna().all()
                        and df[c].nunique() == len(df) and res["info"][c].get("kind") != "row_index"]
                pk = cand[0] if cand else "-"
        shown = "" if (i in shs and shs[i].inline) else "  (CSV / SQLite only)"
        put(r, 1, res["label"] + shown)
        put(r, 2, role_txt[res["kind"]])
        put(r, 3, len(res["df"]), fmt_="#,##0", align=Alignment(horizontal="left"))
        put(r, 4, pk)
        put(r, 5, (sn["time_src"] if sn else (res["R"].get("primary_date") or "-")))
        put(r, 6, res.get("label_col") or "-")
        r += 1
    if rels:
        r += 1
        header(r, ["Many side (Table.Column)", "One side (Table.Column)", "Match %", "", "", ""])
        r += 1
        for x in rels:
            put(r, 1, f"{results[x['from_idx']]['label']}.{x['from_col']}")
            put(r, 2, f"{results[x['to_idx']]['label']}.{x['to_col']}")
            put(r, 3, x["match_pct"] / 100, fmt_="0.0%", align=Alignment(horizontal="left"))
            r += 1
    r += 1

    # ---------------- live KPIs
    section(r, "LIVE KPIs")
    r += 1
    header(r, ["Table", "KPI", "Value", "Basis", "", ""])
    r += 1
    kpi_first = r
    for i in order:
        sh = shs[i]
        res, info, snap, df = sh.res, sh.res["info"], sh.res.get("snap"), sh.df
        if not sh.inline:
            for lbl, val, fm, basis in static_kpi_rows(sh, agg_for):
                put(r, 1, res["label"])
                put(r, 2, lbl)
                put(r, 3, val, fmt_=fm, align=Alignment(horizontal="left"))
                put(r, 4, basis, F_SUB)
                r += 1
            continue
        rows = []
        if sh.latest:
            rows.append((f"{snap['key']} tracked", f"=COUNTIFS({sh.rng(sh.latest)},1)", "#,##0", "latest snapshot per item", False))
        else:
            first = min(sh.base_cols, key=lambda c: df[c].isna().sum())
            rows.append(("Records", f"=COUNTA({sh.rng(first)})", "#,##0", "all rows", False))
        ms = [m for m in (res["R"].get("measures") or []) if m in sh.base_cols and info[m]["type"] == "number"][:2]
        for m in ms:
            ag = agg_for(m, info)
            f, arr = agg_formula(sh, m, ag)
            rows.append((f"{m} ({AGG_WORD[ag]})", f, measure_fmt(info, m, df), "latest value per item" if sh.latest else "all rows", arr))
        if sh.latest and sh.gained:
            m0 = next((m for m in ms if m in sh.gained), next(iter(sh.gained)))
            rows.append((f"{m0} gained over time", f"=SUM({sh.rng(sh.gained[m0])})", "#,##0", "sum of gains between snapshots", False))
        if sh.latest:
            rows.append(("Last snapshot", f"=MAX({sh.rng(snap['time'])})", "yyyy-mm-dd hh:mm", "newest capture time", False))
        lastbase = CL(len(sh.base_cols))
        blk = f"{q(sh.name)}!$A$2:${lastbase}${sh.n + 1}"
        rows.append(("Empty cells", f"=IFERROR(COUNTBLANK({blk})/(ROWS({blk})*COLUMNS({blk})),0)", "0.0%", "share of empty data cells", False))
        for lbl, f, fm, basis, arr in rows[:5]:
            put(r, 1, res["label"])
            put(r, 2, lbl)
            formula(r, 3, f, fm, arr)
            ws.cell(r, 3).alignment = Alignment(horizontal="left")
            put(r, 4, basis, F_SUB)
            r += 1
    kpi_last = r - 1
    r += 1

    # ---------------- driver summaries (pivot-style, formulas)
    primary = next((i for i in order if (shs[i].res["R"].get("measures"))), order[0])
    drivers = pick_drivers(shs[primary], agg_for)
    sh = shs[primary]
    info = sh.res["info"]
    d_info = []
    for (dim, cats, nuniq, eta, pm, how) in drivers:
        section(r, f"TOP DRIVER: {dim}" + (f"  ->  {pm}" if pm else ""))
        r += 1
        crit_latest = f",{sh.rng(sh.latest)},1" if sh.latest else ""
        DIM = sh.rng(dim)
        if pm:
            M = sh.rng(pm)
            word = "Total" if how == "sum" else "Average"
            header(r, [dim, "Records", f"{word} {pm}", "% Share" if how == "sum" else "% vs All", "", ""])
        else:
            header(r, [dim, "Records", "% Share", "", "", ""])
        r += 1
        first_r = r
        tot_r = first_r + len(cats) + (1 if nuniq > len(cats) else 0)
        if not sh.inline:
            # the raw rows are not in this workbook: fill Records / Total / % Share with VALUES from the pre-computed summaries (R['by_dim'])
            recs, vals, all_n, all_val = static_driver_stats(sh, dim, cats, pm, how)
            fm = measure_fmt(info, pm, sh.df) if pm else None
            shown_n, shown_v = 0, 0.0
            for cat, _v in cats:
                k = str(pyval(cat))
                n_c, v_c = int(recs.get(k, 0)), vals.get(k, 0.0)
                shown_n += n_c
                shown_v += v_c
                put(r, 1, pyval(cat))
                put(r, 2, n_c, fmt_="#,##0")
                if pm and how == "sum":
                    put(r, 3, v_c, fmt_=fm)
                    put(r, 4, v_c / all_val if all_val else 0, fmt_="0.0%")
                elif pm:
                    put(r, 3, v_c, fmt_=fm)
                    put(r, 4, (v_c / all_val - 1) if all_val else 0, fmt_="+0.0%;-0.0%;0.0%")
                else:
                    put(r, 3, n_c / all_n if all_n else 0, fmt_="0.0%")
                r += 1
            if nuniq > len(cats):
                put(r, 1, "Other")
                put(r, 2, max(all_n - shown_n, 0), fmt_="#,##0")
                if pm and how == "sum":
                    put(r, 3, all_val - shown_v, fmt_=fm)
                    put(r, 4, (all_val - shown_v) / all_val if all_val else 0, fmt_="0.0%")
                elif pm:
                    put(r, 3, "-")
                else:
                    put(r, 3, max(all_n - shown_n, 0) / all_n if all_n else 0, fmt_="0.0%")
                r += 1
            put(r, 1, "All", F_BOLD)
            put(r, 2, all_n, F_BOLD, fmt_="#,##0")
            if pm:
                put(r, 3, all_val, F_BOLD, fmt_=fm)
                if how == "sum":
                    put(r, 4, 1.0, F_BOLD, fmt_="0.0%")
            else:
                put(r, 3, 1.0, F_BOLD, fmt_="0.0%")
            last_r = r - 1
            ws.conditional_formatting.add(f"B{first_r}:B{last_r}", DataBarRule(start_type="num", start_value=0, end_type="max", color="9DB7D9"))
            if pm:
                ws.conditional_formatting.add(f"C{first_r}:C{last_r}", DataBarRule(start_type="num", start_value=0, end_type="max", color="8FD3B6"))
            d_info.append((dim, cats, pm, how))
            r += 2
            continue
        for cat, _v in cats:
            put(r, 1, pyval(cat))
            crit = f"$A{r}"
            formula(r, 2, f"=COUNTIFS({DIM},{crit}{crit_latest})", "#,##0")
            if pm:
                if how == "sum":
                    formula(r, 3, f"=SUMIFS({M},{DIM},{crit}{crit_latest})", measure_fmt(info, pm, sh.df))
                    formula(r, 4, f"=IFERROR(C{r}/$C${tot_r},0)", "0.0%")
                else:
                    formula(r, 3, f"=IFERROR(AVERAGEIFS({M},{DIM},{crit}{crit_latest}),0)", measure_fmt(info, pm, sh.df))
                    formula(r, 4, f"=IFERROR(C{r}/$C${tot_r}-1,0)", "+0.0%;-0.0%;0.0%")
            else:
                formula(r, 3, f"=IFERROR(B{r}/$B${tot_r},0)", "0.0%")
            r += 1
        if nuniq > len(cats):
            put(r, 1, "Other")
            formula(r, 2, f"=B{tot_r}-SUM(B{first_r}:B{r - 1})", "#,##0")
            if pm and how == "sum":
                formula(r, 3, f"=C{tot_r}-SUM(C{first_r}:C{r - 1})", measure_fmt(info, pm, sh.df))
                formula(r, 4, f"=IFERROR(C{r}/$C${tot_r},0)", "0.0%")
            elif pm:
                put(r, 3, "-")
            else:
                formula(r, 3, f"=IFERROR(B{r}/$B${tot_r},0)", "0.0%")
            r += 1
        put(r, 1, "All", F_BOLD)
        if sh.latest:
            formula(r, 2, f"=COUNTIFS({sh.rng(sh.latest)},1)", "#,##0")
        else:
            formula(r, 2, f"=SUM(B{first_r}:B{r - 1})", "#,##0")
        if pm:
            f, _arr = agg_formula(sh, pm, "sum" if how == "sum" else "mean")
            formula(r, 3, f, measure_fmt(info, pm, sh.df))
            if how == "sum":
                formula(r, 4, f"=SUM(D{first_r}:D{r - 1})", "0.0%")
        else:
            formula(r, 3, f"=SUM(C{first_r}:C{r - 1})", "0.0%")
        for j in range(1, 5):
            ws.cell(r, j).font = F_BOLD
        last_r = r - 1
        # conditional formatting: data bars on the numbers, colour scale on the share
        ws.conditional_formatting.add(f"B{first_r}:B{last_r}", DataBarRule(start_type="num", start_value=0, end_type="max", color="9DB7D9"))
        if pm:
            ws.conditional_formatting.add(f"C{first_r}:C{last_r}", DataBarRule(start_type="num", start_value=0, end_type="max", color="8FD3B6"))
            ws.conditional_formatting.add(f"D{first_r}:D{last_r}", ColorScaleRule(
                start_type="min", start_color="FFFFFF", end_type="max", end_color="7FB3E6") if how == "sum" else ColorScaleRule(
                start_type="min", start_color="F4B6B6", mid_type="num", mid_value=0, mid_color="FFFFFF", end_type="max", end_color="9AD5B1"))
        else:
            ws.conditional_formatting.add(f"C{first_r}:C{last_r}", ColorScaleRule(start_type="min", start_color="FFFFFF", end_type="max", end_color="7FB3E6"))
        d_info.append((dim, cats, pm, how))
        r += 2

    # ---------------- takeaways (plain language, one line each)
    lines = take_lines(results, shs, order, d_info, agg_for)
    for j in range(5):
        ws.cell(take_at + j, 1).value = None
    for j, (txt, warn) in enumerate(lines[:5]):
        c = put(take_at + j, 1, "-  " + txt, F_BASE, FILL_AMBER if warn else None)
        if warn:
            for k in range(2, 7):
                ws.cell(take_at + j, k).fill = FILL_AMBER
    ws.freeze_panes = "A4"
    return kpi_first, kpi_last


def take_lines(results, shs, order, d_info, agg_for):
    """At most 5 short lines in plain words: [(text, is_warning)]."""
    out = []
    tot_rows = sum(len(r["df"]) for r in results)
    qs = [r["R"].get("quality_score") for r in results if r["R"].get("quality_score") is not None]
    out.append((f"{len(results)} table(s), {tot_rows:,} rows" + (f" - data quality {sum(qs) / len(qs):.0f}/100" if qs else ""), False))
    primary = next((i for i in order if shs[i].res["R"].get("measures")), order[0])
    res = shs[primary].res
    snap, summ = res.get("snap"), res.get("snap_summary")
    pm = res["R"].get("primary_measure")
    if snap and summ:
        out.append((f"{summ['keys_last']:,} {snap['key']} items captured {summ['n_times']} times "
                    f"({str(summ['first'])[:10]} to {str(summ['last'])[:10]}); totals count each item once, at its latest value", False))
        e = (summ.get("measures") or {}).get(pm)
        if e and e.get("first_total"):
            ch = (e["latest_total"] - e["first_total"]) / abs(e["first_total"])
            out.append((f"{pm} {'grew' if ch >= 0 else 'fell'} {abs(ch) * 100:.0f}% since the first snapshot "
                        f"({short_num(e['first_total'])} to {short_num(e['latest_total'])})", False))
    else:
        tr = res["R"].get("trend")
        if tr is not None and pm in getattr(tr, "columns", []) and len(tr) >= 3:
            a, b = float(tr[pm].iloc[0]), float(tr[pm].iloc[-1])
            if a:
                out.append((f"{pm} is {'up' if b >= a else 'down'} {abs(b - a) / abs(a) * 100:.0f}% from the first to the last period", False))
    if d_info:
        dim, cats, pm_, how = d_info[0]
        tot = sum(v for _, v in cats)
        if pm_ and how == "sum" and tot:
            allv = float(latest_rows(res)[pm_].sum())
            if allv:
                out.append((f"{dim}: '{cats[0][0]}' brings {cats[0][1] / allv * 100:.0f}% of {pm_}", False))
        elif pm_:
            out.append((f"{dim}: '{cats[0][0]}' is the highest for {pm_} ({short_num(cats[0][1])})", False))
        else:
            out.append((f"{dim}: '{cats[0][0]}' is the most common value ({short_num(cats[0][1])} rows)", False))
    dups = sum(len(r["R"].get("duplicates", [])) for r in results)
    emp = []
    for r in results:
        q_ = r["R"].get("quality")
        if q_ is not None and len(q_):
            row = q_[q_["Metric"] == "Empty cells %"]
            if len(row):
                emp.append(float(row["Value"].iloc[0]))
    if dups:
        out.append((f"{dups:,} repeated row(s) are highlighted in the data sheets - check them before trusting totals", True))
    elif emp and max(emp) >= 10:
        out.append((f"Up to {max(emp):.0f}% of cells are empty in some table - see Audit_&_Schema", True))
    return out[:5]


# ----------------------------------------------------------------------------
# Audit sheet
# ----------------------------------------------------------------------------
def write_audit(ws, results, shs, agg_for, plain):
    ws.sheet_view.showGridLines = False
    heads = ["Table", "Column", "Semantic type", "Aggregation rule", "Role", "Quality checks & cleaning log"]
    ws.append(heads)
    for c in ws[1]:
        c.font, c.fill = F_HDR, FILL_NAVY
        c.alignment = Alignment(horizontal="center", vertical="center")
    rows = []
    for i, res in enumerate(results):
        info, roles, df = res["info"], res["roles"], res["df"]
        prof = (res.get("profile") or {}).get("columns", {})
        per_col, per_table = {}, []
        for step, col, what, cnt in res["log"]:
            txt = f"{step}: {what}" + (f" ({cnt:,})" if cnt else "")
            if col in df.columns:
                per_col.setdefault(col, []).append(txt)
            else:
                per_table.append(txt)
        for w in res.get("notes") or []:
            m = re.match(r"'([^']+)':", w)
            if m and m.group(1) in df.columns:
                per_col.setdefault(m.group(1), []).append(w[len(m.group(0)):].strip())
            else:
                per_table.append(w)
        if res.get("excluded") is not None and len(res["excluded"]):
            per_table.append(f"{len(res['excluded'])} TOTAL row(s) were taken out of the analysis")
        nd = len(res["R"].get("duplicates", []))
        if nd:
            per_table.append(f"{nd:,} repeated row(s) are marked (Is_Duplicate), none deleted")
        rows.append((res["label"], "(whole table)", "-", "-", {"snapshot": "Snapshot Log", "master": "Master Dimension", "records": "Records"}[res["kind"]],
                     f"{len(df):,} rows x {df.shape[1]} columns" + (" | " + " | ".join(per_table) if per_table else "") +
                     ("" if (i in shs and shs[i].inline) else " | raw rows not in this workbook: see the CSV / SQLite database")))
        if i not in shs:
            continue
        for c in df.columns:
            r = prof.get(c)
            kind = (plain or {}).get(r["kind"], r["kind"]) if r else info[c]["type"]
            agg = agg_for(c, info) if roles.get(c) == "measure" else "not combined"
            notes = list(per_col.get(c, []))
            miss = float(df[c].isna().mean() * 100)
            if miss >= 1:
                notes.append(f"{miss:.0f}% empty")
            if r and r.get("note") and r["note"] not in notes:
                notes.append(r["note"])
            rows.append((res["label"], c, kind, agg, roles.get(c, "-"), " | ".join(x for x in notes if x)[:300]))
    for row in rows:
        ws.append([clean_text(x) for x in row])
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:F{len(rows) + 1}"
    for col, w in zip("ABCDEF", (24, 28, 32, 16, 12, 110)):
        ws.column_dimensions[col].width = w
    for row in ws.iter_rows(min_row=2):
        for c in row:
            c.font = F_BASE
        if row[1].value == "(whole table)":
            for c in row:
                c.font, c.fill = F_BOLD, FILL_SOFT


# ----------------------------------------------------------------------------
# public entry
# ----------------------------------------------------------------------------
def formula_problems(wb):
    """Names of functions that would need an _xlfn. prefix (they would show #NAME? in older Excel)."""
    bad = set()
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for c in row:
                v = c.value
                if isinstance(v, ArrayFormula):
                    v = v.text
                if isinstance(v, str) and v.startswith("=") and c.data_type == "f":
                    for fn in re.findall(r"([A-Z][A-Z0-9.]*)\(", v):
                        if fn not in FORMULAE:
                            bad.add(fn)
    return sorted(bad)


def build_workbook(results, rels, path, stem, src_note, agg_for, plain=None):
    """results = the analysed sheets of Step 2 (each has kind / label / df / info / roles / R / log / snap ...).
    Returns the list of data sheets written and the problems found (empty list = fine)."""
    chosen = choose_sheets(results, rels)
    used = {EXEC_TAB.lower(), AUDIT_TAB.lower()}
    shs = {}
    for i in chosen:
        shs[i] = prepare_sheet(results[i], tab_name(results[i]["label"], used), agg_for)
    for sh in shs.values():
        sh.inline = sh.n <= INLINE_MAX_ROWS
    for i, sh in shs.items():
        if sh.inline:
            plan_columns(sh, shs, rels, results)
    wb = Workbook()
    ws_exec = wb.active
    ws_exec.title = EXEC_TAB
    for i in chosen:
        if not shs[i].inline:                  # huge table: kept out of the workbook so Excel stays fast (it is in the CSV / SQLite files)
            continue
        ws = wb.create_sheet(shs[i].name)
        write_data_sheet(ws, shs[i], agg_for)
    ws_audit = wb.create_sheet(AUDIT_TAB)
    order = sorted(chosen, key=lambda i: -table_score(results[i]))
    write_exec(ws_exec, wb, results, rels, shs, order, stem, src_note, agg_for, plain)
    write_audit(ws_audit, results, shs, agg_for, plain)
    ws_exec.sheet_properties.tabColor = NAVY
    ws_audit.sheet_properties.tabColor = "64748B"
    problems = formula_problems(wb)
    try:                                         # accidental '=' text is forced to text; the live formulas above are kept
        import Excel_Safe as ES
        ES.protect_text_cells(wb)
    except ImportError:
        pass
    wb.calculation.fullCalcOnLoad = True         # Excel computes every formula when the file is opened
    wb.save(path)
    return [shs[i].name for i in chosen if shs[i].inline], problems
