#!/usr/bin/env python3
"""
Step3_PowerBI.py - STEP 3 of 3: build a SMART Power BI project (PBIP) for EVERY sheet.

Run:  py Step3_PowerBI.py        (then answer every question by typing a NUMBER)

INPUT  (picked for you)
  Projects/<name>/2_Analyze/<name>_meta.json       <- made by Step2_Analyze.py (+ the clean CSV files next to it)
  One dashboard is built for EACH sheet that Step 2 analyzed.

OUTPUT (in  Projects/<name>/3_PowerBI/ )
  one sub-folder per sheet (S1_..., S2_...) - or one folder if the file had a single sheet.

What makes it smart (works on ANY dataset, nothing is hard-coded):
  1. It READS your clean CSV and profiles it: which measure matters most, which categories
     really DRIVE it (variance explained), how concentrated it is, how measures correlate,
     whether there is a trend / seasonality, whether there are outliers.
  2. It decides what becomes a KPI card, what becomes a chart, and which chart type fits
     (line, donut, bar, treemap, scatter, matrix, stacked mix, area, Top-10 ...).
  3. A chart registry guarantees that the same data is NEVER charted twice
     (same category + same measure appears only once in the whole report).
  4. It writes plain-English "smart findings" and builds dynamic DAX cards
     (e.g. "Top Region", "Peak Month", "Profit % of Sales").

It creates a project folder with:
  <Name>.pbip             -> open this with Power BI Desktop
  <Name>.SemanticModel/   -> the data model: table + Power Query + DAX measures
  <Name>.Report/          -> the report: up to 6 adaptive pages + custom colour theme
  data/<clean>.csv        -> the data file the model reads
  extras/                 -> measures.dax, power_query.m, theme.json, analysis_summary.txt
  README.txt              -> how to open it and what to do if there is a problem

Note: a .pbix file is a closed binary format, so no Python library can write it.
PBIP is Microsoft's official open text format. Open it, then use File > Save as to get a .pbix.
Needs Power BI Desktop (Windows), a recent version.

Needs: nothing extra (only Python standard library).
"""
import csv
import json
import math
import os
import re
import shutil
import string
import sys
import uuid
from datetime import datetime
from collections import defaultdict
from pathlib import Path
from types import SimpleNamespace

try:  # make sure the console can print any character without crashing
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
except Exception:  # noqa: BLE001
    pass

# ============================================================================
# Workspace layout (the same block is in all 3 scripts)
# ============================================================================
BRAIN = Path(__file__).resolve().parent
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



SCHEMA = "https://developer.microsoft.com/json-schemas/fabric/item/report/definition"
PALETTE = ["#2563EB", "#F59E0B", "#10B981", "#EF4444", "#8B5CF6", "#06B6D4", "#F97316", "#64748B"]
NAVY, BG, CARD = "#14213D", "#F3F5F9", "#FFFFFF"
THEMES = {
    "Blue (default)": (["#2563EB", "#F59E0B", "#10B981", "#EF4444", "#8B5CF6", "#06B6D4", "#F97316", "#64748B"], "#14213D"),
    "Green": (["#059669", "#F59E0B", "#2563EB", "#EF4444", "#8B5CF6", "#14B8A6", "#F97316", "#64748B"], "#064E3B"),
    "Purple": (["#7C3AED", "#F59E0B", "#10B981", "#EF4444", "#2563EB", "#EC4899", "#F97316", "#64748B"], "#2E1065"),
    "Orange": (["#EA580C", "#2563EB", "#10B981", "#EF4444", "#8B5CF6", "#06B6D4", "#EAB308", "#64748B"], "#431407"),
}
ENTITY = "Data"
HDR_PREFIX = ""        # text put before page titles when the model has several tables
RECORDS_TITLE = "Records"  # what the word "Records" is called on this table
# Schema versions of the PBIR format (old 1.0.0 files don't allow "visualContainerObjects",
# so newer Power BI Desktop drops every visual that uses them -> report opens with NO charts)
V_REPORT, V_PAGE, V_VISUAL = "3.0.0", "2.0.0", "2.4.0"
MONTHS = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]
NAN = float("nan")


def gid():
    return str(uuid.uuid4())


def vid():
    return uuid.uuid4().hex[:20]


def sq(s):
    """Safe PBIR text literal: 'text' with ' doubled."""
    return "'" + str(s).replace("'", "''") + "'"


def lit(v):
    return {"expr": {"Literal": {"Value": v}}}


def tq(name):
    """Object name in TMDL."""
    return "'" + name.replace("'", "''") + "'"


def dax_col(name):
    return f"{ENTITY}[{name.replace(']', ']]')}]"


def m_str(s):
    s = str(s)
    return '"' + s.replace('"', '""') + '"'


def fmt_num(x, pct=False):
    if x is None or x != x:
        return "n/a"
    if pct:
        return f"{x * 100:.1f}%"
    a = abs(x)
    if a >= 1e9:
        return f"{x / 1e9:.2f}B"
    if a >= 1e6:
        return f"{x / 1e6:.2f}M"
    if a >= 1e4:
        return f"{x / 1e3:.1f}K"
    if abs(x - round(x)) < 1e-9:
        return f"{x:,.0f}"
    return f"{x:,.2f}"


AGG_DAX = {"sum": "SUM", "mean": "AVERAGE", "median": "MEDIAN", "min": "MIN", "max": "MAX"}
AGG_X = {"sum": "SUMX", "mean": "AVERAGEX", "median": "MEDIANX", "min": "MINX", "max": "MAXX"}
AGG_TAG = {"mean": "Avg", "median": "Median", "min": "Min", "max": "Max"}
AGG_LABEL = {"sum": "added up (SUM)", "mean": "averaged (AVERAGE)", "median": "median (MEDIAN)", "min": "lowest (MIN)", "max": "highest (MAX)"}


def agg_of(c):
    """The way Step 2 decided this measure may be combined (old meta files only know 'mean' and 'sum')."""
    a = c.get("agg")
    return a if a in AGG_DAX else "sum"


def is_sum(c):
    return agg_of(c) == "sum"


def lab(name):
    """Friendly label of a measure name."""
    if name.endswith(" (Sum)"):
        return name[:-6]
    for tag in ("Avg", "Median", "Min", "Max"):
        if name.endswith(f" ({tag})"):
            return f"{tag} " + name[:-(len(tag) + 3)]
        if name.endswith(f" (Latest {tag})"):
            return f"{tag} " + name[:-(len(tag) + 10)] + " (latest)"
    if name.endswith(" (Latest)"):
        return name[:-9] + " (latest)"
    return name


def semantic_text(meta):
    """Plain-text block for analysis_summary.txt: how every number is combined + the checks Step 2 raised."""
    L = ["", "HOW THE NUMBERS ARE COMBINED (decided by the meaning engine in Step 2)"]
    for c in meta.get("columns", []):
        if c.get("role") == "measure" and not c.get("derived"):
            d = {"high_is_bad": "   (a HIGH value is BAD)", "high_is_good": "   (a HIGH value is GOOD)"}.get(c.get("direction") or "", "")
            L.append(f"  {c['name']}: {AGG_LABEL[agg_of(c)]}{d}")
    ck = meta.get("semantic_checks") or []
    if ck:
        L.append("DOUBLE-CHECK BEFORE TRUSTING THE NUMBERS")
        L += ["  ! " + x for x in ck]
    if meta.get("excluded_rows"):
        L.append(f"  {meta['excluded_rows']} TOTAL row(s) were removed from the analysis in Step 2 (they are in the Excluded_Rows sheet).")
    return "\n".join(L)


# ============================================================================
# 0) SMART PART: classify the columns, profile the data, find what matters
# ============================================================================
KW_MAIN = ("revenue", "sales", "amount", "income", "turnover", "gmv", "total", "profit", "spend",
           "cost", "price", "value", "quantity", "qty")
NUM_KW = ("profit", "margin", "cost", "discount", "refund", "return", "tax", "shipping", "freight", "expense")
DEN_KW = ("revenue", "sales", "amount", "turnover", "income", "gmv", "total", "price")


def count_rows(csv_path):
    try:
        with open(csv_path, "rb") as f:
            return max(0, sum(1 for _ in f) - 1)
    except OSError:
        return 0


def classify(meta, n_rows):
    """Decide the role of every column from the meta + sizes (no hard-coded names)."""
    cols = {c["name"]: c for c in meta["columns"]}
    base = [c for c in meta["columns"] if not c.get("derived")]
    dt = meta.get("primary_date") if meta.get("primary_date") in cols else None
    allm = [m for m in meta.get("measures", []) if m in cols]
    pm = meta.get("primary_measure") if meta.get("primary_measure") in allm else None
    if pm is None:
        for kw in KW_MAIN:
            hit = next((m for m in allm if kw in m.lower()), None)
            if hit:
                pm = hit
                break
    if pm is None and allm:
        pm = allm[0]
    measures = ([pm] if pm else []) + [m for m in allm if m != pm][:5]
    ids = [c["name"] for c in base if c.get("role") == "id"]
    skip_roles = {"id", "date", "datetime", "measure"}
    cand = [d for d in meta.get("dimensions", []) if d in cols and not cols[d].get("derived")]
    for c in base:
        n = c["name"]
        if n not in cand and n != dt and n not in measures and c.get("role") not in skip_roles \
                and c.get("type") in ("text", "boolean"):
            cand.append(n)
    low, high = [], []
    for d in cand:
        if d in ids or d == dt or d in measures:
            continue
        u = cols[d].get("unique", 0)
        if 2 <= u <= 40:
            low.append(d)
        elif 40 < u <= 5000 and n_rows and u <= 0.5 * n_rows and cols[d].get("type") == "text":
            high.append(d)

    def ok(n, k):
        return n in cols and cols[n].get("unique", 0) >= k

    S = SimpleNamespace(cols=cols, dt=dt, pm=pm, measures=measures, ids=ids, low=low, high=high, n_rows=n_rows)
    S.main_is_sum = (pm is None) or is_sum(cols[pm])
    S.ycol = f"{dt} Year" if dt and ok(f"{dt} Year", 2) else None
    S.qcol = f"{dt} Quarter" if dt and ok(f"{dt} Quarter", 2) else None
    S.mcol = f"{dt} Month" if dt and ok(f"{dt} Month", 2) and f"{dt} Month No" in cols else None
    S.mno = f"{dt} Month No" if S.mcol else None
    S.ymcol = f"{dt} YearMonth" if dt and ok(f"{dt} YearMonth", 3) else None
    S.tcol = S.ymcol or (dt if dt and cols[dt].get("unique", 0) >= 5 else None)
    S.years = cols[S.ycol]["unique"] if S.ycol else 0
    hid = set(meta.get("hidden_columns") or [])
    S.label = meta.get("label_col") if meta.get("label_col") in cols else None
    if S.label and S.label not in S.low + S.high:
        S.high.insert(0, S.label)
    S.snap = meta.get("snapshot")
    if S.snap:
        S.tcol = S.dt
        K = S.snap["key"]
        if K in cols and K not in S.low + S.high and K not in hid and cols[K].get("unique", 0) >= 3:
            S.high.append(K)
    S.low, S.high, S.ids = ([c for c in L_ if c not in hid] for L_ in (S.low, S.high, S.ids))   # hidden columns never appear in charts
    return S


def load_columns(csv_path, S, max_rows=200000):
    """Read only the needed columns (strings interned, numbers as floats). Exact totals for measures."""
    dims = S.low + S.high
    stride = max(1, S.n_rows // max_rows)
    data = {c: [] for c in dims + S.measures + ([S.dt] if S.dt else [])}
    intern = {d: {} for d in dims}
    exact = {m: [0.0, 0] for m in S.measures}
    with open(csv_path, encoding="utf-8-sig", newline="") as f:
        r = csv.reader(f)
        header = next(r)
        idx = {h: i for i, h in enumerate(header)}
        width = len(header)
        mi = [(m, idx[m]) for m in S.measures if m in idx]
        di = [(d, idx[d]) for d in dims if d in idx]
        ti = idx.get(S.dt) if S.dt else None
        for i, row in enumerate(r):
            if len(row) < width:
                row = row + [""] * (width - len(row))
            for m, j in mi:
                try:
                    v = float(row[j])
                except ValueError:
                    v = NAN
                if v == v:
                    exact[m][0] += v
                    exact[m][1] += 1
                if i % stride == 0:
                    data[m].append(v)
            if i % stride:
                continue
            for d, j in di:
                s = row[j]
                data[d].append(intern[d].setdefault(s, s))
            if ti is not None:
                data[S.dt].append(row[ti][:10])
    return data, exact, stride


def pearson(xs, ys):
    n = sx = sy = sxx = syy = sxy = 0.0
    for x, y in zip(xs, ys):
        if x != x or y != y:
            continue
        n += 1
        sx += x
        sy += y
        sxx += x * x
        syy += y * y
        sxy += x * y
    if n < 10:
        return None
    vx, vy = sxx - sx * sx / n, syy - sy * sy / n
    if vx <= 1e-12 or vy <= 1e-12:
        return None
    return (sxy - sx * sy / n) / math.sqrt(vx * vy)


RX_YM = re.compile(r"^(\d{4})-(\d{2})")


def profile_data(meta, S, csv_path):
    """Find out what matters in the data. Returns a dict (or None if the CSV cannot be read)."""
    try:
        data, exact, stride = load_columns(csv_path, S)
    except Exception as e:  # never break the build because of profiling
        print(f"  (note: smart profiling skipped: {e})")
        return None
    cols = S.cols
    prof = {"rows": S.n_rows, "stride": stride, "dims": {}, "corr": [], "time": None}
    pm = S.pm
    vals = data.get(pm) if pm else None
    n_s = len(vals) if vals is not None else (len(next(iter(data.values()))) if data else 0)
    ones = vals is None

    # ---- main measure facts
    if pm:
        clean = [v for v in vals if v == v]
        tot, cnt = exact[pm]
        prof["main_total"] = tot
        prof["main_mean"] = tot / cnt if cnt else None
        if clean:
            sc = sorted(clean)
            prof["main_median"] = sc[len(sc) // 2]
            if S.main_is_sum and tot > 0 and len(sc) >= 100:
                k = max(1, int(len(sc) * 0.01))
                prof["top1pct"] = sum(sc[-k:]) / sum(sc) if sum(sc) > 0 else None
            mu = sum(clean) / len(clean)
            sd = math.sqrt(sum((x - mu) ** 2 for x in clean) / len(clean)) if len(clean) > 1 else 0
            prof["main_cv"] = sd / abs(mu) if mu else None

    # ---- every category: strength (eta^2 adjusted), leaders, concentration
    for d in S.low + S.high:
        groups = data.get(d)
        if not groups:
            continue
        st = {}
        n = s = ss = 0.0
        for i, g in enumerate(groups):
            if g == "":
                continue
            v = 1.0 if ones else vals[i]
            if v != v:
                continue
            e = st.get(g)
            if e is None:
                e = st[g] = [0, 0.0]
            e[0] += 1
            e[1] += v
            n += 1
            s += v
            ss += v * v
        k = len(st)
        if k < 2 or n <= k + 1:
            continue
        info = {"n": k}
        mean = s / n
        sst = ss - n * mean * mean
        if not ones and sst > 1e-12:
            ssb = sum(c * ((t / c) - mean) ** 2 for c, t in st.values())
            eta = ssb / sst
            info["eta"] = max(0.0, 1 - (1 - eta) * (n - 1) / (n - k))
        if S.main_is_sum:
            ranked = sorted(st.items(), key=lambda kv: kv[1][1], reverse=True)
            tot = sum(t for _, (_, t) in ranked)
            if tot > 0:
                info["top"] = (ranked[0][0], ranked[0][1][1] / tot)
                info["top3"] = sum(t for _, (_, t) in ranked[:3]) / tot
                info["bottom"] = (ranked[-1][0], ranked[-1][1][1] / tot)
        else:
            ranked = sorted(st.items(), key=lambda kv: kv[1][1] / kv[1][0], reverse=True)
            info["top"] = (ranked[0][0], ranked[0][1][1] / ranked[0][1][0])
            info["bottom"] = (ranked[-1][0], ranked[-1][1][1] / ranked[-1][1][0])
        prof["dims"][d] = info

    # ---- hierarchical pairs (e.g. Sub-Category inside Category): a matrix of them would be mostly empty
    prof["nested"] = set()
    lows = [d for d in S.low if d in data]
    for i in range(len(lows)):
        for j in range(i + 1, len(lows)):
            a, b = lows[i], lows[j]
            ua, ub = len(set(data[a])), len(set(data[b]))
            combos = len(set(zip(data[a], data[b])))
            if combos <= max(ua, ub) * 1.05:
                prof["nested"].add(frozenset((a, b)))

    # ---- correlations between measures
    ms = [m for m in S.measures if m in data]
    for i in range(len(ms)):
        for j in range(i + 1, len(ms)):
            r = pearson(data[ms[i]], data[ms[j]])
            if r is not None:
                prof["corr"].append((ms[i], ms[j], r))
    prof["corr"].sort(key=lambda t: -abs(t[2]))

    # ---- time behaviour
    if S.dt and data.get(S.dt):
        months = {}
        for i, s_ in enumerate(data[S.dt]):
            m = RX_YM.match(s_)
            if not m:
                continue
            v = 1.0 if ones else vals[i]
            if v != v:
                continue
            e = months.setdefault(s_[:7], [0.0, 0])
            e[0] += v
            e[1] += 1
        ser = sorted((k, (e[0] if S.main_is_sum else e[0] / e[1])) for k, e in months.items())
        if len(ser) >= 3:
            t = {"n": len(ser), "first": ser[0][0], "last": ser[-1][0]}
            v_only = [v for _, v in ser]
            t["trend_r"] = pearson(list(range(len(ser))), v_only)
            half = len(ser) // 2
            a, b = sum(v_only[:half]), sum(v_only[-half:])
            if S.main_is_sum and half >= 2 and a > 0:
                t["growth"] = (b - a) / a
            elif half >= 2 and v_only[:half]:
                a2, b2 = a / half, b / half
                t["growth"] = (b2 - a2) / a2 if a2 else None
            t["peak"] = max(ser, key=lambda x: x[1])
            t["low"] = min(ser, key=lambda x: x[1])
            mu = sum(v_only) / len(v_only)
            t["avg"] = mu
            t["cv"] = (math.sqrt(sum((x - mu) ** 2 for x in v_only) / len(v_only)) / mu) if mu else None
            moy = defaultdict(list)
            for k_, v_ in ser:
                moy[int(k_[5:7])].append(v_)
            if len(ser) >= 18 and len(moy) == 12:
                mm = {k_: sum(v_) / len(v_) for k_, v_ in moy.items()}
                avg = sum(mm.values()) / 12
                if avg > 0:
                    cv = math.sqrt(sum((x - avg) ** 2 for x in mm.values()) / 12) / avg
                    pk = max(mm, key=mm.get)
                    tr = min(mm, key=mm.get)
                    t["season"] = {"cv": cv, "peak": pk, "peak_ratio": mm[pk] / avg, "trough": tr,
                                   "trough_ratio": mm[tr] / avg}
            prof["time"] = t
    return prof


def rank_dims(S, prof):
    """Strongest drivers first."""
    dd = (prof or {}).get("dims", {})

    def key(d):
        e = dd.get(d, {}).get("eta")
        return (-(e if e is not None else -1), S.cols[d].get("unique", 0))
    S.low.sort(key=key)
    S.high.sort(key=key)


def smart_findings(meta, S, prof, main):
    """Plain-English findings computed from the real data."""
    if not prof:
        return []
    F = []
    ml = lab(main)
    pct = bool(S.pm and S.cols[S.pm].get("percent"))
    t = prof.get("time")
    span = f" from {t['first']} to {t['last']}" if t else ""
    if S.pm and prof.get("main_total") is not None:
        if S.main_is_sum:
            F.append(f"The data holds {prof['rows']:,} records{span}; total {ml} is {fmt_num(prof['main_total'])} "
                     f"(about {fmt_num(prof.get('main_mean'))} per record).")
        else:
            F.append(f"The data holds {prof['rows']:,} records{span}; the average {S.pm} is "
                     f"{fmt_num(prof.get('main_mean'), pct)}.")
    else:
        F.append(f"The data holds {prof['rows']:,} records{span}.")
    dd = prof["dims"]
    ranked = [d for d in S.low + S.high if d in dd and dd[d].get("eta") is not None]
    if ranked:
        b = ranked[0]
        e = dd[b]["eta"]
        top = dd[b].get("top")
        txt = f"'{b}' is the strongest driver of {ml}: it explains about {e:.0%} of the variation"
        if top:
            txt += (f"; the leader is {top[0]} ({top[1]:.0%} of the total)" if S.main_is_sum
                    else f"; the best group is {top[0]} (average {fmt_num(top[1], pct)})")
        F.append(txt + ".")
        weak = [d for d in ranked if d in S.low]
        if len(weak) > 1 and dd[weak[-1]]["eta"] < 0.05:
            F.append(f"'{weak[-1]}' has little influence on {ml} (explains only {dd[weak[-1]]['eta']:.0%}): it is not a real driver.")
    for d in S.low + S.high:
        i = dd.get(d)
        if i and S.main_is_sum and i.get("top3") is not None and i["n"] >= 5:
            if i["top3"] >= 0.6:
                F.append(f"{ml} is concentrated: the top 3 of {i['n']} '{d}' values bring {i['top3']:.0%} of the total.")
                break
            if i["top"][1] >= 0.4:
                F.append(f"One '{d}' value ({i['top'][0]}) alone brings {i['top'][1]:.0%} of {ml}.")
                break
    if prof.get("top1pct") and prof["top1pct"] >= 0.10:
        F.append(f"The top 1% of records create {prof['top1pct']:.0%} of {ml}: a few big records weigh a lot.")
    if prof.get("main_median") and prof.get("main_mean") and prof["main_median"] > 0 \
            and prof["main_mean"] / prof["main_median"] >= 1.5:
        F.append(f"The average record ({fmt_num(prof['main_mean'])}) is much bigger than the typical one "
                 f"(median {fmt_num(prof['main_median'])}): read averages with care.")
    if t:
        g = t.get("growth")
        if g is not None and abs(g) >= 0.03:
            F.append(f"{ml} {'rose' if g > 0 else 'fell'} {abs(g):.0%} in the second half of the period compared with the first half.")
        elif g is not None:
            F.append(f"{ml} is flat over time (change of {g:+.0%} between the first and second half).")
        F.append(f"The highest month is {t['peak'][0]} ({fmt_num(t['peak'][1], pct)}); the lowest is {t['low'][0]} "
                 f"({fmt_num(t['low'][1], pct)}).")
        se = t.get("season")
        if se and se["cv"] >= 0.12 and se["peak_ratio"] >= 1.15:
            F.append(f"Seasonality is visible: {MONTHS[se['peak'] - 1]} runs at {se['peak_ratio']:.1f}x the average month, "
                     f"{MONTHS[se['trough'] - 1]} at {se['trough_ratio']:.1f}x.")
    for a, b2, r in prof["corr"][:3]:
        if abs(r) >= 0.5:
            F.append(f"{a} and {b2} move {'together' if r > 0 else 'in opposite directions'} (correlation {r:+.2f}).")
            break
    neg = next(((a, b2, r) for a, b2, r in prof["corr"] if r <= -0.3), None)
    if neg and not (F and f"{neg[0]} and {neg[1]}" in F[-1]):
        F.append(f"{neg[0]} tends to be lower when {neg[1]} is higher (correlation {neg[2]:+.2f}).")
    return F


# ============================================================================
# 1) DAX measures (adaptive)
# ============================================================================
def build_measures(meta, S, prof):
    ms = []  # (name, expr, format, folder)
    cols = S.cols
    M = {"name": {}, "per": {}, "ratios": [], "top": {}, "top10": {}, "unique": [], "peak": None, "median": None}
    ms.append(("Records", f"COUNTROWS({ENTITY})", "#,0", "KPIs"))
    for m in S.measures:
        c = cols[m]
        is_int = c.get("type") == "integer"
        if not is_sum(c):
            ag = agg_of(c)
            fmt = "0.0%" if c.get("percent") else "#,0.00"
            M["name"][m] = f"{m} ({AGG_TAG[ag]})"
            ms.append((M["name"][m], f"{AGG_DAX[ag]}({dax_col(m)})", fmt, "KPIs"))
        else:
            M["name"][m] = f"{m} (Sum)"
            ms.append((M["name"][m], f"SUM({dax_col(m)})", "#,0" if is_int else "#,0.00", "KPIs"))
            M["per"][m] = f"{m} per Record"
            ms.append((M["per"][m], f"DIVIDE([{m} (Sum)], [Records])", "#,0.00", "KPIs"))
    main = M["name"][S.pm] if S.pm else "Records"
    M["main"] = main
    ms.append(("Share of Total %", f"DIVIDE([{main}], CALCULATE([{main}], ALL({ENTITY})))", "0.0%", "KPIs"))

    # ratios found from the names (profit / sales, discount / revenue ...)
    sums = [m for m in S.measures if is_sum(cols[m])]
    for n in sums:
        if len(M["ratios"]) >= 2:
            break
        for dn in sums:
            if dn != n and any(k in n.lower() for k in NUM_KW) and any(k in dn.lower() for k in DEN_KW) \
                    and not any(k in dn.lower() for k in NUM_KW):
                name = f"{n} % of {dn}"
                ms.append((name, f"DIVIDE([{n} (Sum)], [{dn} (Sum)])", "0.0%", "KPIs"))
                M["ratios"].append(name)
                break

    # time intelligence
    if S.ycol and S.mno and S.pm and S.main_is_sum and S.years >= 2:
        yc, mn = dax_col(S.ycol), dax_col(S.mno)
        ms.append((f"{main} PY", f"VAR _y = MAX({yc}) RETURN CALCULATE([{main}], FILTER(ALL({yc}), {yc} = _y - 1))",
                   "#,0", "Time Intelligence"))
        ms.append(("YoY %", f"DIVIDE([{main}] - [{main} PY], [{main} PY])", "0.0%;-0.0%;0.0%", "Time Intelligence"))
        ms.append((f"{main} YTD Running",
                   f"VAR _m = MAX({mn}) RETURN CALCULATE([{main}], FILTER(ALL({mn}), {mn} <= _m))",
                   "#,0", "Time Intelligence"))
    if S.ymcol:
        M["peak"] = "Peak Month"
        ms.append(("Peak Month", f"CONCATENATEX(TOPN(1, VALUES({dax_col(S.ymcol)}), [{main}], DESC), {dax_col(S.ymcol)}, \", \")",
                   None, "Leaders"))

    # dynamic leaders for the 2 strongest categories + Top-10 measures for big categories
    for d in (S.low + S.high)[:2]:
        dc = dax_col(d)
        top = f"Top {d}"
        ms.append((top, f"CONCATENATEX(TOPN(1, VALUES({dc}), [{main}], DESC), {dc}, \", \")", None, "Leaders"))
        share = None
        if S.main_is_sum:
            share = f"Top {d} Share %"
            ms.append((share, f"DIVIDE(MAXX(VALUES({dc}), [{main}]), [{main}])", "0.0%", "Leaders"))
        M["top"][d] = (top, share)
    for d in S.high[:3]:
        name = f"{main} (Top 10 {d})"
        ms.append((name, f"IF(RANKX(ALLSELECTED({dax_col(d)}), [{main}]) <= 10, [{main}])",
                   ms[[x[0] for x in ms].index(main)][2], "Top N"))
        M["top10"][d] = name
    for x in dict.fromkeys(S.ids[:1] + S.high[:2]):      # a column can be both the id and a high-cardinality category: count it once
        name = f"Unique {x}"
        ms.append((name, f"DISTINCTCOUNT({dax_col(x)})", "#,0", "KPIs"))
        M["unique"].append(name)
    if S.pm and S.main_is_sum and prof and prof.get("main_median") and prof.get("main_mean") \
            and prof["main_median"] > 0 and prof["main_mean"] / prof["main_median"] >= 1.5:
        M["median"] = f"Median {S.pm}"
        ms.append((M["median"], f"MEDIAN({dax_col(S.pm)})", "#,0.00", "KPIs"))
    ms.append(("Data Quality Score", str(meta.get("quality_score", 0)), "0.0", "Data Quality"))
    return ms, main, M


# ============================================================================
# 2) Semantic Model (TMDL)
# ============================================================================
DT = {"text": "string", "integer": "int64", "number": "double", "date": "dateTime", "boolean": "boolean"}
MT = {"text": "type text", "integer": "Int64.Type", "number": "type number", "date": "type date", "boolean": "type logical"}


def mtype(c):
    if c["type"] == "date" and c.get("has_time"):
        return "type datetime"
    return MT.get(c["type"], "type text")


def build_tmdl_table(meta, measures, csv_name=""):
    cols = meta["columns"]
    L = [f"table {ENTITY}", f"\tlineageTag: {gid()}", ""]
    for name, expr, fmt, folder in measures:
        L.append(f"\tmeasure {tq(name)} = {expr}")
        if fmt:
            L.append(f"\t\tformatString: {fmt}")
        L += [f"\t\tdisplayFolder: {folder}", f"\t\tlineageTag: {gid()}", ""]
    for c in cols:
        L.append(f"\tcolumn {tq(c['name'])}")
        L.append(f"\t\tdataType: {DT.get(c['type'], 'string')}")
        if c["type"] == "date":
            L.append("\t\tformatString: " + ("yyyy-mm-dd hh:mm" if c.get("has_time") else "yyyy-mm-dd"))
        elif c.get("percent"):
            L.append("\t\tformatString: 0.0%")
        elif c["type"] == "integer" and c["role"] != "id" and not c["name"].endswith("Year"):
            L.append("\t\tformatString: #,0")
        elif c["type"] == "integer":
            L.append("\t\tformatString: 0")
        L.append(f"\t\tlineageTag: {gid()}")
        L.append("\t\tsummarizeBy: none")
        if c["name"] in (meta.get("hidden_columns") or []):
            L.append("\t\tisHidden")
        L.append(f"\t\tsourceColumn: {c['name']}")
        if c.get("derived") and c["name"].endswith(" Month"):
            base = c["name"][:-len(" Month")] + " Month No"
            L.append(f"\t\tsortByColumn: {tq(base)}")
        L += ["", "\t\tannotation SummarizationSetBy = User", ""]

    types = ", ".join("{" + m_str(c["name"]) + ", " + mtype(c) + "}" for c in cols)
    L += [f"\tpartition {ENTITY} = m", "\t\tmode: import", "\t\tsource =",
          "\t\t\t\tlet",
          f'\t\t\t\t    Source = Csv.Document(File.Contents(DataPath & {m_str(csv_name)}), [Delimiter=",", Encoding=65001, QuoteStyle=QuoteStyle.Csv]),',
          "\t\t\t\t    Promoted = Table.PromoteHeaders(Source, [PromoteAllScalars=true]),",
          f'\t\t\t\t    Typed = Table.TransformColumnTypes(Promoted, {{{types}}}, "en-US")',
          "\t\t\t\tin", "\t\t\t\t    Typed", "", "\tannotation PBI_ResultType = Table", ""]
    return "\n".join(L)


def power_query_m(meta, path):
    cols = meta["columns"]
    types = ",\n        ".join("{" + m_str(c["name"]) + ", " + mtype(c) + "}" for c in cols)
    return (f'let\n    Source = Csv.Document(File.Contents({m_str(path)}), [Delimiter=",", Encoding=65001, QuoteStyle=QuoteStyle.Csv]),\n'
            f"    Promoted = Table.PromoteHeaders(Source, [PromoteAllScalars=true]),\n"
            f'    Typed = Table.TransformColumnTypes(Promoted, {{\n        {types}\n    }}, "en-US")\nin\n    Typed\n')


def write_semantic_model(root, name, tables, rels, data_dir):
    """tables = [(table_name, meta, csv_file_name, measures)]. ONE model with every sheet + the links between them."""
    global ENTITY
    sm = root / f"{name}.SemanticModel"
    (sm / "definition" / "tables").mkdir(parents=True, exist_ok=True)
    (sm / ".platform").write_text(json.dumps({
        "$schema": "https://developer.microsoft.com/json-schemas/fabric/gitIntegration/platformProperties/2.0.0/schema.json",
        "metadata": {"type": "SemanticModel", "displayName": name},
        "config": {"version": "2.0", "logicalId": gid()}}, indent=2), encoding="utf-8")
    (sm / "definition.pbism").write_text(json.dumps({"version": "4.2", "settings": {}}, indent=2), encoding="utf-8")
    (sm / "definition" / "database.tmdl").write_text("database\n\tcompatibilityLevel: 1600\n", encoding="utf-8")
    names = [t_[0] for t_ in tables]
    order = ",".join(f'"{n}"' for n in ["DataPath"] + names)
    (sm / "definition" / "model.tmdl").write_text(
        "model Model\n\tculture: en-US\n\tdefaultPowerBIDataSourceVersion: powerBI_V3\n"
        "\tsourceQueryCulture: en-US\n"
        f"\tannotation PBI_QueryOrder = [{order}]\n\n"
        + "".join(f"ref table {n}\n\n" for n in names) + "ref expression DataPath\n", encoding="utf-8")
    folder = str(Path(data_dir).resolve()) + os.sep
    (sm / "definition" / "expressions.tmdl").write_text(
        f'expression DataPath = {m_str(folder)} meta [IsParameterQuery=true, Type="Text", IsParameterQueryRequired=true]\n'
        f"\tlineageTag: {gid()}\n\n\tannotation PBI_ResultType = Text\n", encoding="utf-8")
    keep = ENTITY
    for tname, meta, csv_name, measures in tables:
        ENTITY = tname
        (sm / "definition" / "tables" / f"{tname}.tmdl").write_text(build_tmdl_table(meta, measures, csv_name), encoding="utf-8")
    ENTITY = keep
    if rels:
        (sm / "definition" / "relationships.tmdl").write_text("".join(
            f"relationship {gid()}\n\tfromColumn: {r['from_table']}.{tq(r['from_col'])}\n"
            f"\ttoColumn: {r['to_table']}.{tq(r['to_col'])}\n\n" for r in rels), encoding="utf-8")
    return sm


# ============================================================================
# 3) Report (PBIR) - visual primitives
# ============================================================================
def col_field(c, t=None):
    return {"Column": {"Expression": {"SourceRef": {"Entity": t or ENTITY}}, "Property": c}}


def meas_field(m, t=None):
    return {"Measure": {"Expression": {"SourceRef": {"Entity": t or ENTITY}}, "Property": m}}


def proj(field, prop, kind, active=False, t=None):
    p = {"field": field, "queryRef": f"{t or ENTITY}.{prop}", "nativeQueryRef": prop}
    if active:
        p["active"] = True
    return p


def P(kind, name, active=False, t=None):
    """Projection of a column ('c') or a measure ('m'). t = table (default: the table being built)."""
    return proj(col_field(name, t) if kind == "c" else meas_field(name, t), name, kind, active, t)


def retitle(s):
    if s and RECORDS_TITLE != "Records":
        return re.sub(r"\bRecords\b", RECORDS_TITLE, s)
    return s


def container_objects(title=None, bg=CARD, border=True, shadow=True):
    o = {
        "background": [{"properties": {"show": lit("true"), "color": {"solid": {"color": lit(f"'{bg}'")}},
                                       "transparency": lit("0D")}}],
        "border": [{"properties": {"show": lit("true" if border else "false"),
                                   "color": {"solid": {"color": lit("'#E2E8F0'")}}, "radius": lit("10D")}}],
        "dropShadow": [{"properties": {"show": lit("true" if shadow else "false")}}],
    }
    if title:
        o["title"] = [{"properties": {"show": lit("true"), "text": lit(sq(retitle(title))),
                                      "fontColor": {"solid": {"color": lit(f"'{NAVY}'")}}, "fontSize": lit("12D")}}]
    else:
        o["title"] = [{"properties": {"show": lit("false")}}]
    return o


class Page:
    def __init__(self, pid, title):
        self.id, self.title, self.visuals, self.z = pid, title, [], 0

    def add(self, vtype, x, y, w, h, query=None, objects=None, vco=None, sort=None):
        v = {"$schema": f"{SCHEMA}/visualContainer/{V_VISUAL}/schema.json", "name": vid(),
             "position": {"x": round(x, 2), "y": round(y, 2), "z": self.z, "height": round(h, 2), "width": round(w, 2),
                          "tabOrder": self.z},
             "visual": {"visualType": vtype, "drillFilterOtherVisuals": True}}
        if query:
            v["visual"]["query"] = {"queryState": query}
            if sort:
                fld, direction = sort
                v["visual"]["query"]["sortDefinition"] = {"sort": [{"field": fld, "direction": direction}],
                                                          "isDefaultSort": True}
        if objects:
            v["visual"]["objects"] = objects
        if vco:
            v["visual"]["visualContainerObjects"] = vco
        self.visuals.append(v)
        self.z += 1


def textbox(page, x, y, w, h, paragraphs, bg=CARD, border=False):
    paras = [{"textRuns": [{"value": t, "textStyle": {"fontSize": f"{s}pt", "fontWeight": wt, "color": col}}]}
             for t, s, wt, col in paragraphs]
    page.add("textbox", x, y, w, h, objects={"general": [{"properties": {"paragraphs": paras}}]},
             vco=container_objects(bg=bg, border=border, shadow=False))


def card(page, x, y, w, h, measure, title, size=24, t=None):
    page.add("card", x, y, w, h, query={"Values": {"projections": [P("m", measure, False, t)]}},
             objects={"labels": [{"properties": {"fontSize": lit(f"{size}D"), "color": {"solid": {"color": lit(f"'{NAVY}'")}}}}],
                      "categoryLabels": [{"properties": {"show": lit("false")}}]},
             vco=container_objects(title=title))


def slicer(page, x, y, w, h, column, title, mode="Dropdown"):
    # No container title: the slicer's own header already shows the field name (it was written twice before).
    page.add("slicer", x, y, w, h, query={"Values": {"projections": [P("c", column, True)]}},
             objects={"data": [{"properties": {"mode": lit(f"'{mode}'")}}]},
             vco=container_objects(title=None, shadow=False))


def viz(page, vtype, x, y, w, h, roles, title, sort=None, objects=None):
    page.add(vtype, x, y, w, h, query={r: {"projections": p} for r, p in roles.items()},
             objects=objects, vco=container_objects(title=title), sort=sort)


def header(page, title, subtitle):
    textbox(page, 0, 0, 1280, HEADER_H, [(HDR_PREFIX + title, 20, "bold", "#FFFFFF"), (subtitle, 10, "normal", "#CBD5E1")], bg=NAVY)


LABELS = {"labels": [{"properties": {"show": lit("true")}}]}
LEGEND_BOTTOM = {"legend": [{"properties": {"show": lit("true"), "position": lit("'Bottom'")}}]}
LEGEND_RIGHT_LABELS = {"legend": [{"properties": {"show": lit("true"), "position": lit("'Right'")}}],
                       "labels": [{"properties": {"show": lit("true")}}]}


def layout(p, rows, y0, y1, gap=14, x0=20, x1=1260):
    """rows = [[(weight, fn), ...], ...]; every row is stretched to the full width, rows share the height."""
    rows = [[(w, f) for w, f in r if f] for r in rows]
    rows = [r for r in rows if r]
    if not rows:
        return
    h = (y1 - y0 - gap * (len(rows) - 1)) / len(rows)
    for ri, r in enumerate(rows):
        y = y0 + ri * (h + gap)
        tot = sum(w for w, _ in r)
        avail = (x1 - x0) - gap * (len(r) - 1)
        x = x0
        for w, f in r:
            ww = avail * w / tot
            f(p, x, y, ww, h)
            x += ww + gap


def auto_rows(specs):
    """Arrange 1..6 specs (most important first) in a balanced grid."""
    s = [f for f in specs if f][:6]
    n = len(s)
    if n == 0:
        return []
    if n == 1:
        return [[(1, s[0])]]
    if n == 2:
        return [[(1, s[0]), (1, s[1])]]
    if n == 3:
        return [[(2, s[0]), (1, s[1])], [(1, s[2])]]
    if n == 4:
        return [[(1, s[0]), (1, s[1])], [(1, s[2]), (1, s[3])]]
    if n == 5:
        return [[(2, s[0]), (1, s[1])], [(1, s[2]), (1, s[3]), (1, s[4])]]
    return [[(1, s[0]), (1, s[1]), (1, s[2])], [(1, s[3]), (1, s[4]), (1, s[5])]]


# ============================================================================
# 4) Smart page builder: decides cards / charts, never repeats the same data
# ============================================================================
class Builder:
    def __init__(self, meta, S, prof, measures, main, M):
        self.meta, self.S, self.prof, self.ms, self.main, self.M = meta, S, prof, measures, main, M
        self.mn = [m[0] for m in measures]
        self.cols = S.cols
        self.used = set()
        self.rot = 0
        self.findings = smart_findings(meta, S, prof, main)

    # ---- registry: one (category, measure) pair = one chart in the WHOLE report
    def claim(self, *key):
        if key in self.used:
            return False
        self.used.add(key)
        return True

    def mk(self, vtype, roles, title, sort=None, objects=None):
        return lambda p, x, y, w, h: viz(p, vtype, x, y, w, h, roles, title, sort, objects)

    # ---- chart specs
    def line(self, cat, measure, title=None, series=None, area=False):
        if not cat or measure not in self.mn or not self.claim("t", cat, measure, series):
            return None
        roles = {"Category": [P("c", cat, True)], "Y": [P("m", measure)]}
        if series:
            roles["Series"] = [P("c", series, True)]
        return self.mk("areaChart" if area else "lineChart", roles, title or f"{lab(measure)} over time",
                       objects=LEGEND_BOTTOM if series else None)

    def col_asc(self, cat, measure, title=None):
        """Column chart for naturally ordered categories (years, quarters, months, ratings)."""
        if not cat or measure not in self.mn or not self.claim(cat, measure):
            return None
        return self.mk("clusteredColumnChart", {"Category": [P("c", cat, True)], "Y": [P("m", measure)]},
                       title or f"{lab(measure)} by {cat}", sort=(col_field(cat), "Ascending"), objects=LABELS)

    def dim(self, d, measure, share=False, title=None):
        if d in self.S.high:
            return self.top10(d) if measure == self.main else None
        if measure not in self.mn or not self.claim(d, measure):
            return None
        c = self.cols[d]
        n = c.get("unique", 0)
        t = title or f"{lab(measure)} by {d}"
        cat, y = [P("c", d, True)], [P("m", measure)]
        if c.get("type") in ("integer", "number"):
            return self.mk("clusteredColumnChart", {"Category": cat, "Y": y}, t,
                           sort=(col_field(d), "Ascending"), objects=LABELS)
        srt = (meas_field(measure), "Descending")
        if share and 2 <= n <= 6:
            return self.mk("donutChart", {"Category": cat, "Y": y}, t, sort=srt, objects=LEGEND_RIGHT_LABELS)
        if n <= 15:
            return self.mk("clusteredBarChart", {"Category": cat, "Y": y}, t, sort=srt, objects=LABELS)
        return self.mk("treemap", {"Group": cat, "Values": y}, t, sort=srt, objects=LABELS)

    def top10(self, d):
        name = self.M["top10"].get(d)
        if not name or not self.claim(d, "top10", self.main):
            return None
        return self.mk("clusteredBarChart", {"Category": [P("c", d, True)], "Y": [P("m", name)]},
                       f"Top 10 {d} by {lab(self.main)}", sort=(meas_field(name), "Descending"), objects=LABELS)

    def scatter(self, d, ma, mb, size="Records"):
        if ma not in self.mn or mb not in self.mn or not self.claim("sc", d, ma, mb):
            return None
        roles = {"Category": [P("c", d, True)], "X": [P("m", ma)], "Y": [P("m", mb)]}
        if size and size not in (ma, mb):
            roles["Size"] = [P("m", size)]
        return self.mk("scatterChart", roles, f"{lab(mb)} vs {lab(ma)} by {d}")

    def matrix(self, r, c, measure):
        if not self.claim("mx", r, c, measure):
            return None
        return self.mk("pivotTable", {"Rows": [P("c", r, True)], "Columns": [P("c", c, True)],
                                      "Values": [P("m", measure)]}, f"{lab(measure)}: {r} x {c}")

    def mix(self, tcol, d, measure):
        if not tcol or not self.claim("mix", tcol, d, measure):
            return None
        return self.mk("columnChart", {"Category": [P("c", tcol, True)], "Series": [P("c", d, True)],
                                              "Y": [P("m", measure)]},
                       f"{lab(measure)} mix by {d} over time", objects=LEGEND_BOTTOM)

    def rr(self, dims, fn):
        """Round-robin: successive charts use DIFFERENT categories (more variety, less repetition)."""
        n = len(dims)
        for k in range(n):
            d = dims[(self.rot + k) % n]
            s = fn(d)
            if s:
                self.rot = (self.rot + k + 1) % n
                return d, s
        return None, None

    def first(self, dims, fn):
        for d in dims:
            s = fn(d)
            if s:
                return d, s
        return None, None

    # ---- helpers
    def other_measures(self):
        return [self.M["name"][m] for m in self.S.measures if self.M["name"][m] != self.main]

    def slicer_cols(self, n=3, with_year=True):
        out = [self.S.ycol] if (with_year and self.S.ycol) else []
        out += [d for d in self.S.low if self.cols[d].get("unique", 0) <= 12][:n]
        return out[:n + (1 if with_year and self.S.ycol else 0)]

    def slicer_row(self, p, cols_, y=76, h=58, x0=20, total=1240, gap=20):
        if not cols_:
            return
        w = (total - gap * (len(cols_) - 1)) / len(cols_)
        for i, c in enumerate(cols_):
            slicer(p, x0 + i * (w + gap), y, w, h, c, c)

    def subtitle(self, kind):
        S, prof, ml = self.S, self.prof or {}, lab(self.main)
        dd = prof.get("dims", {})
        t = prof.get("time")
        if kind == "overview":
            bits = [f"{ml}: {fmt_num(prof['main_total'], bool(S.pm and S.cols[S.pm].get('percent')))}"
                    if prof.get("main_total") is not None and S.main_is_sum else
                    (f"{ml}: {fmt_num(prof.get('main_mean'), bool(S.pm and S.cols[S.pm].get('percent')))}" if prof.get("main_mean") is not None else None),
                    f"{prof['rows']:,} records" if prof.get("rows") else None,
                    f"{t['first']} to {t['last']}" if t else None]
            return " | ".join(b for b in bits if b) or "Executive overview"
        if kind == "breakdown":
            r = [d for d in S.low + S.high if dd.get(d, {}).get("eta") is not None]
            if r:
                return f"'{r[0]}' is the strongest driver of {ml} (explains {dd[r[0]]['eta']:.0%} of the variation)"
            return f"Where does {ml} come from?"
        if kind == "measures":
            c = (prof.get("corr") or [None])[0]
            if c and abs(c[2]) >= 0.3:
                return f"{c[0]} and {c[1]} are linked (correlation {c[2]:+.2f}) - see which categories break the pattern"
            return "How the measures behave per category: efficiency, ratios and volume"
        if kind == "trends":
            if t and t.get("season") and t["season"]["cv"] >= 0.12:
                return f"Seasonal pattern detected: peak in {MONTHS[t['season']['peak'] - 1]}, low in {MONTHS[t['season']['trough'] - 1]}"
            if t and t.get("growth") is not None:
                return f"{ml} {'grew' if t['growth'] > 0 else 'declined'} {abs(t['growth']):.0%} between the first and second half"
            return "Time behaviour of the main measures"
        return ""

    # ---- KPI cards
    def kpis(self):
        S, M, main = self.S, self.M, self.main
        nums, texts = [], []
        nums.append((main, "Records" if main == "Records" else lab(main), 22))
        if "YoY %" in self.mn:
            nums.append(("YoY %", "Growth vs previous year", 22))
        for r in M["ratios"][:1]:
            nums.append((r, r, 22))
        for m in self.other_measures()[:1]:
            nums.append((m, lab(m), 22))
        if main != "Records":
            nums.append(("Records", "Records", 22))
        for u in M["unique"][:1]:
            nums.append((u, u, 22))
        if S.pm and M["per"].get(S.pm) and main != M["per"][S.pm]:
            nums.append((M["per"][S.pm], f"{lab(main)} per record", 22))
        if M["median"]:
            nums.append((M["median"], f"Median {S.pm}", 22))
        for d, (top, share) in M["top"].items():
            texts.append((top, f"Top {d}", 16))
            if share:
                nums.append((share, f"Top {d} share", 22))
        if M["peak"]:
            texts.append((M["peak"], "Peak month", 16))
        out, seen = [], set()
        for k in nums[:5] + texts[:1] + nums[5:] + texts[1:]:
            if k[0] not in seen:
                seen.add(k[0])
                out.append(k)
        return out[:6]

    # ================= pages =================
    def page_overview(self):
        S, main = self.S, self.main
        p = Page("overview", "Executive Overview")
        header(p, self.meta["title"], self.subtitle("overview"))
        kp = self.kpis()
        kw = (1240 - 20 * (len(kp) - 1)) / len(kp)
        for i, (m, t, sz) in enumerate(kp):
            card(p, 20 + i * (kw + 20), 76, kw, 92, m, t, sz if len(kp) <= 6 else 18)
        sl = self.slicer_cols(3)
        top_y = 180
        if sl:
            self.slicer_row(p, sl, y=180, h=58)
            top_y = 250
        lead = self.line(S.tcol, main, f"{lab(main)} over time") if S.tcol else None
        best = next((d for d in S.low if 2 <= self.cols[d].get("unique", 0) <= 6), None)
        side = self.dim(best, main, share=True) if best else None
        if lead is None:
            _, lead = self.first(S.low + S.high, lambda d: self.dim(d, main))
        if side is None:
            _, side = self.first(S.low, lambda d: self.dim(d, main, share=True))
        pool = []
        for d in S.low:
            s = self.dim(d, main)
            if s:
                pool.append(s)
                if len(pool) == 2:
                    break
        t10 = None
        for d in S.high[:1]:
            t10 = self.top10(d)
        if t10:
            pool.append(t10)
        if len(pool) < 3:
            for m in self.other_measures():
                s = self.rr(S.low, lambda d: self.dim(d, m))[1]
                if s:
                    pool.append(s)
                    break
        rows = [[(2, lead), (1, side)] if lead and side else [(1, lead or side)], [(1, s) for s in pool[:3]]]
        layout(p, [[(w, f) for w, f in r if f] for r in rows], top_y, 706)
        return p

    def page_breakdown(self):
        S, main = self.S, self.main
        specs = []
        for d in S.low:
            s = self.dim(d, main)
            if s:
                specs.append(s)
            if len(specs) == 3:
                break
        cand = [d for d in S.low if 2 <= self.cols[d].get("unique", 0) <= 12]
        nested = (self.prof or {}).get("nested", set())
        pair = next(((a, b) for i, a in enumerate(cand) for b in cand[i + 1:] if frozenset((a, b)) not in nested), None)
        if pair:
            mx = self.matrix(pair[0], pair[1], main)
            if mx:
                specs.append(mx)
        for d in S.high[:2]:
            s = self.top10(d)
            if s:
                specs.append(s)
        per = self.M["per"].get(S.pm) if S.pm else None
        if per:
            for d in S.low[:2]:
                s = self.dim(d, per)
                if s:
                    specs.append(s)
        if len(specs) < 2:
            return None
        p = Page("breakdown", "Breakdown & Drivers")
        header(p, "Breakdown & Drivers", self.subtitle("breakdown"))
        self.slicer_row(p, self.slicer_cols(3), y=76)
        layout(p, auto_rows(specs), 146, 706)
        return p

    def page_measures(self):
        S, M, main = self.S, self.M, self.main
        specs = []
        mm = [m for m in S.measures if M["name"][m] in self.mn]
        # scatter of the most related pair, one point per category member
        pairs = [(a, b) for a, b, r in (self.prof or {}).get("corr", [])] or \
                [(mm[i], mm[j]) for i in range(len(mm)) for j in range(i + 1, len(mm))]
        sd = next((d for d in S.low + S.high if 4 <= self.cols[d].get("unique", 0) <= 40 and d not in S.high), None) \
            or (S.high[0] if S.high else None)
        if sd and pairs:
            a, b = pairs[0]
            specs.append(self.scatter(sd, M["name"][a], M["name"][b]))
        for r in M["ratios"]:
            s = self.rr(S.low, lambda d: self.dim(d, r))[1]
            specs.append(s)
        for m in self.other_measures()[:3]:
            s = self.rr(S.low, lambda d: self.dim(d, m))[1]
            specs.append(s)
        per = M["per"].get(S.pm) if S.pm else None
        if per:
            specs.append(self.rr(S.low, lambda d: self.dim(d, per))[1])
        specs.append(self.rr(S.low, lambda d: self.dim(d, "Records"))[1])
        if len([s for s in specs if s]) < 2:
            return None
        p = Page("measures", "Measures & Efficiency")
        header(p, "Measures & Efficiency", self.subtitle("measures"))
        self.slicer_row(p, self.slicer_cols(2), y=76)
        layout(p, auto_rows(specs), 146, 706)
        return p

    def page_trends(self):
        S, M, main = self.S, self.M, self.main
        if not S.tcol:
            return None
        specs = []
        mixd = next((d for d in S.low if 2 <= self.cols[d].get("unique", 0) <= 8 and (d, main) not in self.used), None)
        if mixd:
            specs.append(self.mix(S.tcol, mixd, main))
        if S.mcol and S.years >= 2:
            specs.append(self.line(S.mcol, main, f"{lab(main)}: month by month, one line per year", series=S.ycol))
        elif S.mcol:
            specs.append(self.col_asc(S.mcol, main, f"{lab(main)} by calendar month"))
        ytd = f"{main} YTD Running"
        if S.mcol and S.ycol and ytd in self.mn:
            specs.append(self.line(S.mcol, ytd, f"Running total: {lab(main)} (cumulative per year)", series=S.ycol, area=True))
        if S.ycol:
            specs.append(self.col_asc(S.ycol, main, f"{lab(main)} by year"))
            if "YoY %" in self.mn:
                specs.append(self.col_asc(S.ycol, "YoY %", "Year-over-year growth"))
        for m in self.other_measures()[:2]:
            specs.append(self.line(S.tcol, m, f"{lab(m)} over time"))
        if S.qcol and S.years < 2:
            specs.append(self.col_asc(S.qcol, main, f"{lab(main)} by quarter"))
        if len([s for s in specs if s]) < 2:
            return None
        p = Page("trends", "Trends & Seasonality")
        header(p, "Trends & Seasonality", self.subtitle("trends"))
        if S.dt:
            slicer(p, 20, 76, 400, 58, S.dt, f"{S.dt} range", mode="Between")
        x = 440
        for d in S.low[:2]:
            slicer(p, x, 76, 400, 58, d, d)
            x += 420
        layout(p, auto_rows(specs), 146, 706)
        return p

    def page_details(self):
        S, M = self.S, self.M
        p = Page("details", "Details")
        header(p, "Details", "Full drill-down table - filter with the slicers")
        sl = S.low[:4]
        self.slicer_row(p, sl or self.slicer_cols(3), y=76, x0=20, total=1240)
        row_level = bool(S.ids) or any(self.cols[d].get("unique", 0) > 40 for d in S.high)
        base = [c["name"] for c in self.meta["columns"] if not c.get("derived")]
        keep = ([S.dt] if S.dt else []) + S.ids[:1] + S.high[:1] + S.low[:5]
        keep = [c for c in keep if c in base][:7]
        projs = [P("c", c) for c in keep]
        if row_level:
            projs += [P("c", m) for m in S.measures[:4]]
        else:
            projs += [P("m", self.M["name"][m]) for m in S.measures[:4]] + [P("m", "Records")]
        if not projs:
            return None
        p.add("tableEx", 20, 146, 1240, 560, query={"Values": {"projections": projs}},
              vco=container_objects(title="Detail table"))
        return p

    def build(self):
        pages = [self.page_overview(), self.page_breakdown(), self.page_measures(), self.page_trends(),
                 self.page_details()]
        return [p for p in pages if p and p.visuals]


# ============================================================================
# 4b) SNAPSHOT LOGS and LINKED SHEETS
#     A snapshot log repeats the same items at every capture, so numbers are never added up over time:
#     totals = value at the LATEST snapshot ; growth = what was GAINED between snapshots.
# ============================================================================
def write_latest_csv(csv_path, key, time_col, out):
    """Keep only the newest row of every item (the 'current state'), used to profile the data."""
    with open(csv_path, encoding="utf-8-sig", newline="") as f:
        r = csv.reader(f)
        header = next(r)
        ki, ti = header.index(key), header.index(time_col)
        best = {}
        for row in r:
            if len(row) <= max(ki, ti):
                continue
            k, tm = row[ki], row[ti]
            if k not in best or tm >= best[k][0]:
                best[k] = (tm, row)
    with open(out, "w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f)
        w.writerow(header)
        for _, row in best.values():
            w.writerow(row)
    return len(best)


def build_snapshot_measures(meta, S, prof):
    """Measures for a snapshot log. Every item is counted ONCE: with its most recent value up to the moment
    shown (the end of the filter / the point of the chart). Nothing is ever added up over time."""
    sn = meta["snapshot"]
    K, T = sn["key"], sn["time"]
    cols, E = S.cols, ENTITY
    tc, kc = dax_col(T), dax_col(K)
    ITEMS = f"CALCULATETABLE(VALUES({kc}), REMOVEFILTERS({tc}))"          # every item under the other filters
    def LAST(mc_):
        """That item's newest capture up to _t in which THIS measure has a value (a BLANK in the newest snapshot does not hide the last known value)."""
        return f"VAR _lt = CALCULATE(MAX({tc}), REMOVEFILTERS({tc}), {tc} <= _t, NOT ISBLANK({mc_}))"
    ms = []
    M = {"name": {}, "per": {}, "ratios": [], "top": {}, "top10": {}, "unique": [], "peak": None, "median": None, "gain": {}}
    ms.append(("Records", f"VAR _t = MAX({tc}) RETURN SUMX({ITEMS}, VAR _lt = CALCULATE(MAX({tc}), REMOVEFILTERS({tc}), {tc} <= _t) RETURN IF(ISBLANK(_lt), 0, 1))", "#,0", "KPIs"))
    for m in S.measures:
        c = cols[m]
        mc = dax_col(m)
        is_int = c.get("type") == "integer"
        inner = f"{LAST(mc)} RETURN CALCULATE({{agg}}({mc}), REMOVEFILTERS({tc}), {tc} = _lt)"
        if not is_sum(c):
            ag = agg_of(c)
            name, fmt_ = f"{m} (Latest {AGG_TAG[ag]})", ("0.0%" if c.get("percent") else "#,0.00")
            ms.append((name, f"VAR _t = MAX({tc}) RETURN {AGG_X[ag]}({ITEMS}, " + inner.format(agg=AGG_DAX[ag]) + ")", fmt_, "KPIs"))
        else:
            name = f"{m} (Latest)"
            ms.append((name, f"VAR _t = MAX({tc}) RETURN SUMX({ITEMS}, " + inner.format(agg="SUM") + ")", "#,0" if is_int else "#,0.00", "KPIs"))
            M["per"][m] = f"{m} per {K}"
            ms.append((M["per"][m], f"DIVIDE([{name}], [Records])", "#,0.00", "KPIs"))
        M["name"][m] = name
        d = (sn.get("delta") or {}).get(m)
        if d and d in cols:
            g = f"Gain in {m}"
            ms.append((g, f"SUM({dax_col(d)})", "#,0", "Growth"))
            M["gain"][m] = g
    main = M["name"][S.pm] if S.pm else "Records"
    M["main"] = main
    ms.append(("Snapshot Count", f"DISTINCTCOUNT({tc})", "#,0", "KPIs"))
    ms.append(("Last Snapshot", f"MAX({tc})", "yyyy-mm-dd hh:mm", "KPIs"))
    uname = f"Unique {K}"
    ms.append((uname, f"DISTINCTCOUNT({kc})", "#,0", "KPIs"))
    M["unique"].append(uname)
    ms.append(("Share of Total %", f"DIVIDE([{main}], CALCULATE([{main}], ALLSELECTED()))", "0.0%", "KPIs"))
    for d in (S.low + S.high)[:2]:
        dc = dax_col(d)
        top = f"Top {d}"
        ms.append((top, f"CONCATENATEX(TOPN(1, VALUES({dc}), [{main}], DESC), {dc}, \", \")", None, "Leaders"))
        share = None
        if S.main_is_sum:
            share = f"Top {d} Share %"
            ms.append((share, f"DIVIDE(MAXX(VALUES({dc}), [{main}]), [{main}])", "0.0%", "Leaders"))
        M["top"][d] = (top, share)
    fmt_main = next(x[2] for x in ms if x[0] == main)
    for d in S.high[:3]:
        name = f"{main} (Top 10 {d})"
        ms.append((name, f"IF(RANKX(ALLSELECTED({dax_col(d)}), [{main}]) <= 10, [{main}])", fmt_main, "Top N"))
        M["top10"][d] = name
    ms.append(("Data Quality Score", str(meta.get("quality_score", 0)), "0.0", "Data Quality"))
    return ms, main, M


class SnapshotBuilder(Builder):
    """Pages for a snapshot log. `ref` = (table, name column) of a linked sheet that gives names to the items."""

    def __init__(self, meta, S, prof, measures, main, M, ref=None):
        super().__init__(meta, S, prof, measures, main, M)
        self.sn, self.ref = meta["snapshot"], ref
        drv = smart_findings(meta, S, prof, main)[1:] if prof else []
        self.findings = list(self.sn.get("findings") or []) + drv
        self.gain = M["gain"].get(S.pm) if S.pm else None
        self.top_name = self.top_gain_name = None
        if ref:
            rt, rc = ref
            fm = next(x[2] for x in measures if x[0] == main)
            self.top_name = f"{main} (Top 10 {rc})"
            measures.append((self.top_name, f"IF(RANKX(ALLSELECTED({rt}[{rc}]), [{main}]) <= 10, [{main}])", fm, "Top N"))
            self.mn.append(self.top_name)
            if self.gain:
                self.top_gain_name = f"{self.gain} (Top 10 {rc})"
                measures.append((self.top_gain_name, f"IF(RANKX(ALLSELECTED({rt}[{rc}]), [{self.gain}]) <= 10, [{self.gain}])", "#,0", "Top N"))
                self.mn.append(self.top_gain_name)

    def subtitle(self, kind):
        if kind == "overview":
            s = (self.sn.get("summary") or {})
            e = (s.get("measures") or {}).get(self.S.pm, {})
            bits = [f"{lab(self.main)}: {fmt_num(e['latest_total'])}" if e.get("latest_total") is not None else None,
                    f"{s.get('n_times', self.sn.get('n_times'))} snapshots ({str(s.get('first', ''))[:10]} to {str(s.get('last', ''))[:10]})" if s else None,
                    f"{s.get('keys_last'):,} {self.sn['key']} items" if s.get("keys_last") else None]
            return " | ".join(b for b in bits if b) or "Snapshot log"
        return super().subtitle(kind)

    def kpis(self):
        out = [(self.main, lab(self.main), 22)]
        if self.gain:
            out.append((self.gain, f"{self.S.pm} gained in period", 22))
        for m in self.other_measures()[:1]:
            out.append((m, lab(m), 22))
        out.append(("Records", "Records", 22))
        out.append(("Snapshot Count", "Snapshots taken", 22))
        out.append(("Last Snapshot", "Last snapshot", 16))
        return out[:6]

    def gain_col(self, g, title):
        if not self.claim("g", self.S.dt, g):
            return None
        return self.mk("clusteredColumnChart", {"Category": [P("c", self.S.dt, True)], "Y": [P("m", g)]}, title)

    def names_chart(self, measure_plain, measure_top, title):
        """Top 10 items with their NAMES (from the linked sheet) - or their codes if there is no linked sheet."""
        if self.ref and measure_top:
            rt, rc = self.ref
            if not self.claim("names", rt, rc, measure_plain):
                return None
            return self.mk("clusteredBarChart", {"Category": [P("c", rc, True, rt)], "Y": [P("m", measure_top)]}, title,
                           sort=(meas_field(measure_top), "Descending"), objects=LABELS)
        if measure_plain == self.main:
            for d in self.S.high:
                s = self.top10(d)
                if s:
                    return s
        return None

    def page_overview(self):
        S, main = self.S, self.main
        p = Page("overview", "Executive Overview")
        header(p, self.meta["title"], self.subtitle("overview"))
        kp = self.kpis()
        kw = (1240 - 20 * (len(kp) - 1)) / len(kp)
        for i, (m, t_, sz) in enumerate(kp):
            card(p, 20 + i * (kw + 20), 76, kw, 92, m, t_, sz)
        slicer(p, 20, 180, 420, 58, S.dt, "Snapshot range", mode="Between")
        sl = [d for d in S.low if self.cols[d].get("unique", 0) <= 12][:2]
        for i, d in enumerate(sl):
            slicer(p, 460 + i * 400, 180, 380, 58, d, d)
        lead = self.line(S.dt, main, f"{lab(main)}: total at each snapshot")
        side = self.gain_col(self.gain, f"{S.pm} gained between snapshots") if self.gain else None
        if side is None:
            side = next((self.line(S.dt, m, f"{lab(m)}: total at each snapshot") for m in self.other_measures()), None)
        best = next((d for d in S.low if 2 <= self.cols[d].get("unique", 0) <= 6), None)
        pool = []
        if best:
            pool.append(self.dim(best, main, share=True))
        nm = self.names_chart(main, self.top_name, f"Top 10 by {lab(main)}")
        if nm:
            pool.append(nm)
        if self.gain and self.top_gain_name:
            pool.append(self.names_chart(self.gain, self.top_gain_name, f"Top 10 by {S.pm} gained"))
        for d in S.low:
            if len([x for x in pool if x]) >= 3:
                break
            pool.append(self.dim(d, main))
        rows = [[(2, lead), (1, side)] if lead and side else [(1, lead or side)], [(1, s) for s in pool if s][:3]]
        layout(p, [[(w, f) for w, f in r if f] for r in rows], 250, 706)
        return p

    def page_trends(self):
        S, M, main = self.S, self.M, self.main
        specs = []
        mixd = next((d for d in S.low if 2 <= self.cols[d].get("unique", 0) <= 8), None)
        if self.gain and mixd and self.claim("mixg", S.dt, mixd, self.gain):
            specs.append(self.mk("columnChart", {"Category": [P("c", S.dt, True)], "Series": [P("c", mixd, True)],
                                                         "Y": [P("m", self.gain)]},
                                 f"{S.pm} gained between snapshots, by {mixd}", objects=LEGEND_BOTTOM))
        if mixd:
            specs.append(self.line(S.dt, main, f"{lab(main)} at each snapshot, by {mixd}", series=mixd))
        for m in self.other_measures()[:2]:
            specs.append(self.line(S.dt, m, f"{lab(m)}: total at each snapshot"))
            base = next((k for k, v in M["name"].items() if v == m), None)
            g = M["gain"].get(base) if base else None
            if g:
                specs.append(self.gain_col(g, f"{base} gained between snapshots"))
        if len([s for s in specs if s]) < 2:
            return None
        p = Page("trends", "Growth & Trends")
        header(p, "Growth & Trends", "How the numbers moved from one snapshot to the next")
        slicer(p, 20, 76, 400, 58, S.dt, "Snapshot range", mode="Between")
        x = 440
        for d in S.low[:2]:
            slicer(p, x, 76, 400, 58, d, d)
            x += 420
        layout(p, auto_rows(specs), 146, 706)
        return p


def cross_page(B, rel, D_meta, D_S, D_table):
    """A page that mixes fields of two linked sheets (B = builder of the many side)."""
    S, main = B.S, B.main
    dims = [d for d in D_S.low if d not in B.cols][:3]
    lab_col = D_S.label
    specs = []
    gain = getattr(B, "gain", None)
    for d in dims:
        n = D_S.cols[d].get("unique", 0)
        if not B.claim("x", D_table, d, main):
            continue
        roles = {"Category": [P("c", d, True, D_table)], "Y": [P("m", main)]}
        srt = (meas_field(main), "Descending")
        t_ = f"{lab(main)} by {d}"
        specs.append((lambda r=roles, t__=t_, s_=srt, n_=n: B.mk("clusteredBarChart" if n_ <= 15 else "treemap",
                                                                  r if n_ <= 15 else {"Group": r["Category"], "Values": r["Y"]}, t__, sort=s_, objects=LABELS)))
    if gain and dims:
        d = next((x for x in dims if D_S.cols[x].get("unique", 0) <= 8), None)
        if d and B.claim("x", D_table, d, gain, "t"):
            specs.append(lambda d=d: B.mk("columnChart", {"Category": [P("c", S.dt, True)], "Series": [P("c", d, True, D_table)],
                                                                   "Y": [P("m", gain)]}, f"{S.pm} gained between snapshots, by {d}", objects=LEGEND_BOTTOM))
    if lab_col:
        keep = [lab_col] + [d for d in D_S.low if d != lab_col][:2]
        projs = [P("c", c, False, D_table) for c in keep] + [P("m", main)] + ([P("m", gain)] if gain else [])
        specs.append(lambda projs=projs: (lambda p, x, y, w, h: p.add(
            "tableEx", x, y, w, h, query={"Values": {"projections": projs}}, vco=container_objects(title=f"{D_table}: ranking"),
            sort=(meas_field(main), "Descending"))))
    specs = [s() if callable(s) else s for s in specs]
    specs = [s for s in specs if s]
    if len(specs) < 1:
        return None
    p = Page("cross", "Sheets Connected")
    header(p, "Sheets Connected", f"{rel['from_table']}[{rel['from_col']}] is linked to {rel['to_table']}[{rel['to_col']}] - charts here use fields of both sheets")
    x = 20
    sl = dims[:2]
    for d in sl:
        p.add("slicer", x, 76, 400, 58, query={"Values": {"projections": [P("c", d, True, D_table)]}},
              objects={"data": [{"properties": {"mode": lit("'Dropdown'")}}]}, vco=container_objects(title=None, shadow=False))
        x += 420
    if getattr(S, "snap", None):
        slicer(p, x, 76, 400, 58, S.dt, "Snapshot range", mode="Between")
    layout(p, auto_rows(specs), 146, 706)
    return p


# ============================================================================
# 4c) CLEAN LAYOUT: every page = filters + one KPI row + at most 4 charts in a 2x2 grid, short titles, no repeated chart,
#     no text boxes (the only text is ONE short bullet list on the last page)
# ============================================================================
MAX_CHARTS = 4           # charts per page (a 2x2 grid); with the KPI row that is at most 5 visual elements
MAX_CARDS = 4
MAX_SLICERS = 3
GAP = 16                 # ONE gap used everywhere: header/filters/cards/charts, vertical and horizontal
MARGIN = 16              # left, right and bottom margin (same as the gap)
CONTENT_W = 1280 - 2 * MARGIN        # 1248
HEADER_H = 76           # dark title band: title + one line under it, fully visible
TOP_Y = HEADER_H + GAP   # first row under the header
BOTTOM_Y = 720 - MARGIN  # last row ends here
SLICER_H = 68
CARD_H = 72
MAX_BULLETS = 5
DATE_LIKE = re.compile(r"(date|time|month|year|quarter|period|captured|snapshot|_at\b|day\b)", re.I)
STAT_WORDS = re.compile(r"skew|z-?score|iqr|fence|pearson|spearman|\bR2\b|\bstd\b|percentile|moving avg|correlation", re.I)


def _words(name, n):
    """'sudokupad_solves (Latest)' -> 'Sudokupad Solves' (first n words, no brackets, no underscores)."""
    t = re.sub(r"\(.*?\)", " ", str(name))
    t = re.sub(r"[_\-]+", " ", t).strip()
    g = re.match(r"(?i)^gain in (.+)$", t)
    if g:                                              # 'Gain in solves' -> 'Solves Gained'
        return _words(g.group(1), max(1, n - 1)) + " Gained"
    g = re.match(r"(?i)^(.+?) per (.+)$", t)
    if g:                                              # 'solves per record' -> 'Solves per Record'
        return f"{_words(g.group(1), 1)} per {_words(g.group(2), 1)}"
    w = [x for x in re.sub(r"\s+", " ", t).strip().split(" ") if x]
    return " ".join(x[:1].upper() + x[1:] for x in w[:n]) or str(name)[:14]


def _fields(v):
    """(columns, measures) used by a visual, in order: lists of (role, name)."""
    cols, ms = [], []
    for role, d in (v["visual"].get("query", {}).get("queryState", {}) or {}).items():
        for pr in d.get("projections", []):
            f = pr.get("field", {})
            (cols if "Column" in f else ms).append((role, pr.get("nativeQueryRef", "")))
    return cols, ms


def short_title(v):
    """A 2-4 word title made from the fields of the visual (e.g. 'Solves by Difficulty', 'Rating Over Time')."""
    t = _short_title(v)
    if len(t.split()) > 4:                              # too long: keep only the first word of the measure part
        head, sep, tail = t.partition(" by ")
        t = (head.split()[0] + sep + tail) if sep else " ".join(t.split()[:4])
    return " ".join(t.split()[:4])


def _short_title(v):
    vt = v["visual"]["visualType"]
    cols, ms = _fields(v)
    cat = next((n for r, n in cols if r in ("Category", "Group", "Rows", "Series")), cols[0][1] if cols else "")
    m = ms[0][1] if ms else ""
    if vt == "scatterChart" and len(ms) >= 2:
        return f"{_words(ms[1][1], 1)} vs {_words(ms[0][1], 1)}"
    if vt == "pivotTable":
        return f"{_words(cols[0][1], 1)} x {_words(cols[1][1], 1)}" if len(cols) >= 2 else _words(m, 2)
    if "Top 10" in m and cat:
        return f"Top 10 {_words(cat, 2)}"
    if not m:
        return _words(cat, 3)
    if re.search(r"(?i)\bYTD\b", m) and (not cat or DATE_LIKE.search(cat) or vt in ("lineChart", "areaChart")):
        # the running year-to-date line gets its own name instead of a second '... Over Time' on the same page
        base = re.sub(r"(?i)\s*\bYTD\b.*$", "", re.sub(r"[_\-]+", " ", m)).strip()
        return f"{_words(base or m, 2)} YTD"
    if cat and (DATE_LIKE.search(cat) or vt in ("lineChart", "areaChart")):
        return f"{_words(m, 2)} Over Time" if not re.match(r"(?i)^gain in", re.sub(r"[_\-]+", " ", m)) else f"{_words(m, 2)} per Snapshot"
    if cat:
        return f"{_words(m, 2)} by {_words(cat, 2)}"      # underscores are spaces first, so 'Ref_Designators' reads 'Ref Designators', not 'Ref'
    return _words(m, 3)


def set_title(v, text):
    vco = v["visual"].setdefault("visualContainerObjects", {})
    vco["title"] = [{"properties": {"show": lit("true"), "text": lit(sq(text)),
                                    "fontColor": {"solid": {"color": lit(f"'{NAVY}'")}}, "fontSize": lit("12D")}}]


def _is_header(v):
    return v["visual"]["visualType"] == "textbox" and v["position"]["y"] == 0 and v["position"]["height"] == HEADER_H


def _cut_header(v, n=70):
    try:
        runs = v["visual"]["objects"]["general"][0]["properties"]["paragraphs"]
        sub = runs[1]["textRuns"][0]
        if len(sub["value"]) > n:
            sub["value"] = sub["value"][:n].rsplit(" ", 1)[0].rstrip(" ,;|-") + "..."
    except (KeyError, IndexError):
        pass


def _place(v, x, y, w, h):
    v["position"].update(x=round(x, 2), y=round(y, 2), width=round(w, 2), height=round(h, 2))


def recompose_page(p, used_pairs, used_cards, used_slicers):
    """Re-arranges ONE page: header / filters / KPI row / chart grid. Returns the page (or None when nothing is left)."""
    if getattr(p, "keep", False):
        return p
    head = next((v for v in p.visuals if _is_header(v)), None)
    slicers, cards, charts, tables = [], [], [], []
    for v in p.visuals:
        vt = v["visual"]["visualType"]
        if v is head or vt == "textbox":
            continue
        if vt == "slicer":
            col = _fields(v)[0][0][1] if _fields(v)[0] else None
            if col not in [c for c, _ in slicers]:
                slicers.append((col, v))
        elif vt == "card":
            m = _fields(v)[1][0][1] if _fields(v)[1] else None
            if m not in used_cards:
                used_cards.add(m)
                cards.append(v)
        elif vt == "tableEx":
            tables.append(v)
        else:
            cols, ms = _fields(v)
            pairs = {(c[1], m[1]) for c in cols for m in ms}
            if pairs and pairs <= used_pairs:
                continue                                   # the same (category, measure) pair was already drawn somewhere
            used_pairs |= pairs
            charts.append(v)
    charts, cards = charts[:MAX_CHARTS], cards[:MAX_CARDS]
    slicers = [v for _, v in slicers][:MAX_SLICERS]
    if not charts and not tables:
        return None
    if tables and not charts:
        tables = tables[:2]
    visuals = ([head] if head else [])
    y = TOP_Y
    if head:
        _cut_header(head)
    if slicers:
        w = (CONTENT_W - GAP * (len(slicers) - 1)) / len(slicers)
        for i, v in enumerate(slicers):
            _place(v, MARGIN + i * (w + GAP), y, w, SLICER_H)
        visuals += slicers
        y += SLICER_H + GAP
    if cards:
        w = (CONTENT_W - GAP * (len(cards) - 1)) / len(cards)
        for i, v in enumerate(cards):
            _place(v, MARGIN + i * (w + GAP), y, w, CARD_H)
            set_title(v, _words(_fields(v)[1][0][1], 3) if _fields(v)[1] else "")
        visuals += cards
        y += CARD_H + GAP
    gap, y1 = GAP, BOTTOM_Y
    body = tables if (tables and not charts) else charts
    n = len(body)
    if n:
        if tables and not charts:
            h = (y1 - y - gap * (n - 1)) / n
            for i, v in enumerate(body):
                _place(v, MARGIN, y + i * (h + gap), CONTENT_W, h)
        else:
            rows = [body[:2], body[2:4]] if n > 2 else [body]
            h = (y1 - y - gap * (len(rows) - 1)) / len(rows)
            for ri, r in enumerate(rows):
                w = (CONTENT_W - gap * (len(r) - 1)) / len(r)
                for ci, v in enumerate(r):
                    _place(v, MARGIN + ci * (w + gap), y + ri * (h + gap), w, h)
    for v in body:
        if v["visual"]["visualType"] != "tableEx":
            set_title(v, short_title(v))
    visuals += body
    p.visuals = visuals
    return p


def recompose(pages):
    """The whole report: no repeated chart, no text boxes, 4 charts per page at most. Pages that end up empty are dropped."""
    used_pairs, used_cards, used_slicers, out = set(), set(), set(), []
    for p in pages:
        q_ = recompose_page(p, used_pairs, used_cards, used_slicers)
        if q_:
            out.append(q_)
    return out


def _first_sentence(t, n=96):
    t = re.sub(r"\s+", " ", str(t)).strip()
    t = re.split(r"(?<=[.!?])\s", t)[0]
    if len(t) > n:
        t = t[:n].rsplit(" ", 1)[0].rstrip(" ,;:-") + "..."
    return t


def make_bullets(items):
    """At most 5 short plain-language lines, one per fact, made from the numbers of the analysis (no statistics words)."""
    out = []
    for label, tname, B, meta, dq in items:
        sn, S, prof = meta.get("snapshot"), B.S, B.prof or {}
        pm = S.pm
        if sn and sn.get("summary"):
            sm = sn["summary"]
            out.append(f"{label}: {sm.get('keys_last', 0):,} {sn['key']} items, {sm.get('n_times', sn.get('n_times'))} snapshots")
            e = (sm.get("measures") or {}).get(pm)
            if e and e.get("first_total"):
                ch = (e["latest_total"] - e["first_total"]) / abs(e["first_total"])
                out.append(f"{pm}: {fmt_num(e['first_total'])} to {fmt_num(e['latest_total'])} ({ch:+.0%}) since the first snapshot")
        else:
            out.append(f"{label}: {meta.get('rows', 0):,} rows, data quality {meta.get('quality_score', 0):.0f}/100")
            dd = prof.get("dims", {})
            best = max(((d, i.get("eta")) for d, i in dd.items() if i.get("eta") is not None), key=lambda t: t[1], default=None)
            if best and pm and best[1] >= 0.1:
                out.append(f"'{best[0]}' matters most for {pm}")
            t = prof.get("time") or {}
            if t.get("growth") is not None and pm:
                out.append(f"{pm} {'grew' if t['growth'] > 0 else 'fell'} {abs(t['growth']):.0%} between the first and second half of the period")
        for r in meta.get("top_insights", []):
            if isinstance(r, dict) and r.get("Category") == "Quality" and r.get("Priority") == "High" and not STAT_WORDS.search(r.get("Insight", "")):
                out.append(f"{label}: " + _first_sentence(r["Insight"], 80))
                break
    seen, res = set(), []
    for b in out:
        if b not in seen:
            seen.add(b)
            res.append(b)
    return res[:MAX_BULLETS]


def final_insights_page(items, rels):
    """The ONLY text of the report: one short bullet list (max 5 lines) + a data-quality card per analysed table (max 3)."""
    bullets = make_bullets(items)
    if not bullets:
        return None
    p = Page("insights", "Key Takeaways")
    header(p, "Key Takeaways", "Automatic, in plain words")
    cs = [(dq, f"Quality {lbl}"[:28], 22, tb) for lbl, tb, b, m, dq in items][:3]
    # compact quality cards (standard width, stacked) on the left, the summary box next to them: nothing is stretched over the whole page
    cw, ch, cgap = 300, 92, GAP
    for i, (m, t_, sz, tb) in enumerate(cs):
        card(p, MARGIN, TOP_Y + i * (ch + cgap), cw, ch, m, t_, sz, tb)
    left_h = len(cs) * ch + max(len(cs) - 1, 0) * cgap
    textbox(p, MARGIN + cw + GAP, TOP_Y, CONTENT_W - cw - GAP, max(left_h, 70 + 44 * len(bullets)),
            [("What stands out", 14, "bold", NAVY)] + [(f"-  {b}", 12, "normal", "#1E293B") for b in bullets], bg=CARD, border=True)
    return p


MAX_PAGES = 6            # the whole report: never more than this many pages
MAX_ANALYTIC = 4         # tables that get charts (the best ones)
MAX_DETAIL = 3           # tables shown as detail tables on the last page


def table_rank(meta, S):
    """How worth charting is a table? Real numbers to analyse first, then size, dates, snapshots."""
    n = len(S.measures)
    rows = meta.get("rows", 0) or 0
    return (1000 if (n and rows >= 8) else 0) + 60 * min(n, 6) + 10 * math.log10(rows + 1) + (30 if S.dt else 0) + (25 if meta.get("snapshot") else 0)


def details_combined(entries, n_other):
    """ONE page with the detail tables (the biggest tables that are not charted). entries = [(label, table, meta)]."""
    p = Page("details", "Details")
    header(p, "Details", "The main tables of the file. Every other table is in the Excel report and the SQLite database"
           + (f" ({n_other} more)" if n_other else ""))
    gap, top, bottom = GAP, TOP_Y, BOTTOM_Y
    SMALL_ROWS = 15

    def put_table(x, y, w, h, label, tname, meta, ncols):
        keep = [c["name"] for c in meta["columns"] if not c.get("derived")][:ncols]
        if keep:
            p.add("tableEx", x, y, w, h,
                  query={"Values": {"projections": [P("c", c, False, tname) for c in keep]}},
                  vco=container_objects(title=f"{label}  ({meta.get('rows', 0):,} rows)"))

    is_small = [(e[2].get("rows", 0) or 0) < SMALL_ROWS for e in entries]
    if sum(is_small) < 2:                                   # fewer than two small reference tables: plain vertical stack
        is_small = [False] * len(entries)
    big = [e for e, sm in zip(entries, is_small) if not sm]
    small = [e for e, sm in zip(entries, is_small) if sm]
    avail = bottom - top
    if small:
        # small reference tables go side by side in ONE row (no tall empty frames stacked under each other)
        hs = avail if not big else max(180, min(300, 90 + 30 * max((e[2].get("rows", 0) or 1) for e in small)))
    else:
        hs = 0
    hb = (avail - (hs + gap if small and big else 0))
    y = top
    if big:
        h = (hb - gap * (len(big) - 1)) / len(big)
        for label, tname, meta in big:
            put_table(MARGIN, y, CONTENT_W, h, label, tname, meta, 9)
            y += h + gap
    if small:
        m = len(small)
        w = (CONTENT_W - gap * (m - 1)) / m
        ncols = 7 if m == 2 else 5
        for i, (label, tname, meta) in enumerate(small):
            put_table(MARGIN + i * (w + gap), y, w, hs, label, tname, meta, ncols)
        p.keep = True        # recompose() would stack only 2 tables full-width: keep this side-by-side arrangement as built
    return p


def spec_page(label, tname, meta, pid):
    """Explorer page for a specification-like table: slicers on its labels + the table itself (no totals, no charts)."""
    nice = re.sub(r"_+", " ", label).strip()
    nice = ("Merged tables: " + nice[len("merged "):]) if nice.lower().startswith("merged ") else nice
    p = Page(pid, nice)
    header(p, nice[:60], f"{meta.get('rows', 0):,} rows - filter with the slicers; every row keeps its own unit")
    cols = [c for c in meta["columns"] if not c.get("derived")]
    NOT_FILTER = re.compile(r"(\(note\)|\(base unit\)|source page|source table|_\d+)\s*$", re.I)      # notes / page labels make poor filters
    cand = [c for c in cols if c.get("type") in ("text", "boolean") and 2 <= (c.get("unique") or 0) <= 60
            and c.get("role") in ("dimension", "text") and not NOT_FILTER.search(c["name"])]
    sl = [c["name"] for c in sorted(cand, key=lambda c: (c.get("missing_pct", 0) > 40, c.get("unique") or 0))][:3]
    if sl:
        w = (CONTENT_W - GAP * (len(sl) - 1)) / len(sl)
        for i, c in enumerate(sl):
            p.add("slicer", MARGIN + i * (w + GAP), TOP_Y, w, SLICER_H, query={"Values": {"projections": [P("c", c, True, tname)]}},
                  objects={"data": [{"properties": {"mode": lit("'Dropdown'")}}]}, vco=container_objects(title=None, shadow=False))
    keep = [c["name"] for c in cols][:10]
    _ty = TOP_Y + SLICER_H + GAP if sl else TOP_Y
    p.add("tableEx", MARGIN, _ty, CONTENT_W, BOTTOM_Y - _ty, query={"Values": {"projections": [P("c", c, False, tname) for c in keep]}},
          vco=container_objects(title=f"{nice[:40]}  ({meta.get('rows', 0):,} rows)"))
    return p


def summary_page(metas, n_hidden):
    """Used when no table has numbers worth charting (for example a datasheet): 3 numbers + ONE short list of the main tables."""
    p = Page("overview", "Overview")
    p.keep = True
    header(p, "Specification Explorer", "Nothing is added up here: browse the tables page by page")
    tot = sum(m.get("rows", 0) or 0 for m in metas)
    kp = [(f"{len(metas) + n_hidden}", "tables found"), (f"{tot:,}", "rows in the main tables"), (f"{len(metas)}", "interactive pages")]
    for i, (v, t_) in enumerate(kp):
        textbox(p, 20 + i * 420, 76, 400, 86, [(v, 28, "bold", NAVY), (t_, 10, "normal", "#475569")], bg=CARD, border=True)
    lines = [f"{re.sub(r'_+', ' ', str(m.get('sheet_name', m['table']))).strip()[:34]}: {m.get('rows', 0):,} rows x {len(m['columns'])} columns" for m in metas[:MAX_BULLETS]]
    if n_hidden:
        lines = lines[:MAX_BULLETS - 1] + [f"{n_hidden} more table(s): Excel report / SQLite database"]
    textbox(p, 20, 184, 1240, 60 + 36 * len(lines),
            [("Main tables", 14, "bold", NAVY)] + [("-  " + x, 12, "normal", "#1E293B") for x in lines], bg=CARD, border=True)
    return p


def build_pages(meta, S, prof, measures, main, M):
    return Builder(meta, S, prof, measures, main, M).build()


def validate(tables, pages, tmdl_texts):
    """Cross-check everything the report points at BEFORE writing files. tables = [(table, meta, measures)]."""
    errs, own, seen_m = [], {}, set()
    for tname, meta, measures in tables:
        cols = {c["name"] for c in meta["columns"]}
        mnames = [m[0] for m in measures]
        low = [x.lower() for x in mnames]
        if len(set(low)) != len(low):
            errs.append(f"duplicate measure names in {tname}")
        if {c.lower() for c in cols} & set(low):
            errs.append(f"measure/column name clash in {tname}: {sorted({c for c in cols if c.lower() in set(low)})}")
        if len(cols) != len(meta["columns"]):
            errs.append(f"duplicate column names in {tname}")
        for x in low:
            if x in seen_m:
                errs.append(f"measure name used in two tables: {x}")
            seen_m.add(x)
        own[tname] = cols | set(mnames)
    allcols = set().union(*[{c["name"] for c in m["columns"]} for _, m, _ in tables])
    for txt in tmdl_texts:
        for ln in txt.splitlines():
            if ln.strip().startswith("sortByColumn:"):
                ref = ln.split(":", 1)[1].strip().strip("'").replace("''", "'")
                if ref not in allcols:
                    errs.append(f"sortByColumn points to missing column: {ref}")
    seen = {}

    def walk(o):
        if isinstance(o, dict):
            for kind in ("Column", "Measure"):
                f = o.get(kind)
                if isinstance(f, dict) and "Property" in f:
                    ent = f["Expression"]["SourceRef"]["Entity"]
                    if f["Property"] not in own.get(ent, ()):
                        errs.append(f"visual uses a field that does not exist: {ent}.{f['Property']}")
            for v in o.values():
                walk(v)
        elif isinstance(o, list):
            for v in o:
                walk(v)
    for p in pages:
        if not p.visuals:
            errs.append(f"page '{p.title}' is empty")
        for v in p.visuals:
            walk(v)
            vis = v["visual"]
            if vis["visualType"] in ("textbox", "slicer", "card", "tableEx"):
                continue
            qs = vis.get("query", {}).get("queryState", {})
            sig = tuple(sorted((r, pr["queryRef"]) for r, d in qs.items() for pr in d["projections"]))
            if sig in seen:
                errs.append(f"same chart twice: {p.title} / {seen[sig]} -> {sig}")
            seen[sig] = p.title
    return errs


def apply_renames(pages, rename):
    """rename = {(table, old measure name): new name}. Rewrites every visual that points at a renamed measure."""
    if not rename:
        return

    def walk(o):
        if isinstance(o, dict):
            m = o.get("Measure")
            if isinstance(m, dict) and "Property" in m:
                key = (m["Expression"]["SourceRef"]["Entity"], m["Property"])
                if key in rename:
                    m["Property"] = rename[key]
            if "queryRef" in o and "nativeQueryRef" in o:
                ent, _, prop = o["queryRef"].partition(".")
                if (ent, prop) in rename and "Measure" in (o.get("field") or {}):
                    o["queryRef"] = f"{ent}.{rename[(ent, prop)]}"
                    o["nativeQueryRef"] = rename[(ent, prop)]
            for v in o.values():
                walk(v)
        elif isinstance(o, list):
            for v in o:
                walk(v)
    for p in pages:
        for v in p.visuals:
            walk(v)


def theme_json():
    return {
        "name": "Auto Analytics", "dataColors": PALETTE, "background": CARD, "foreground": NAVY,
        "tableAccent": PALETTE[0], "good": "#10B981", "neutral": "#F59E0B", "bad": "#EF4444",
        "maximum": PALETTE[0], "center": "#F59E0B", "minimum": "#CBD5E1",
        "textClasses": {
            "callout": {"fontSize": 28, "fontFace": "Segoe UI Semibold", "color": NAVY},
            "title": {"fontSize": 12, "fontFace": "Segoe UI Semibold", "color": NAVY},
            "header": {"fontSize": 11, "fontFace": "Segoe UI Semibold", "color": NAVY},
            "label": {"fontSize": 10, "fontFace": "Segoe UI", "color": "#475569"}},
        "visualStyles": {"*": {"*": {
            "title": [{"fontFace": "Segoe UI Semibold", "fontColor": {"solid": {"color": NAVY}}}],
            "categoryAxis": [{"gridlineShow": False}],
            "valueAxis": [{"gridlineColor": {"solid": {"color": "#E2E8F0"}}}]}}},
    }


def write_report(root, name, pages):
    rp = root / f"{name}.Report"
    d = rp / "definition"
    (d / "pages").mkdir(parents=True, exist_ok=True)
    (rp / "StaticResources" / "RegisteredResources").mkdir(parents=True, exist_ok=True)
    (rp / ".platform").write_text(json.dumps({
        "$schema": "https://developer.microsoft.com/json-schemas/fabric/gitIntegration/platformProperties/2.0.0/schema.json",
        "metadata": {"type": "Report", "displayName": name},
        "config": {"version": "2.0", "logicalId": gid()}}, indent=2), encoding="utf-8")
    (rp / "definition.pbir").write_text(json.dumps({
        "$schema": "https://developer.microsoft.com/json-schemas/fabric/item/report/definitionProperties/2.0.0/schema.json",
        "version": "4.0", "datasetReference": {"byPath": {"path": f"../{name}.SemanticModel"}}}, indent=2), encoding="utf-8")
    (d / "version.json").write_text(json.dumps({"$schema": f"{SCHEMA}/versionMetadata/1.0.0/schema.json", "version": "2.0.0"}, indent=2), encoding="utf-8")
    (d / "report.json").write_text(json.dumps({
        "$schema": f"{SCHEMA}/report/{V_REPORT}/schema.json",
        "themeCollection": {
            "baseTheme": {"name": "CY24SU10", "reportVersionAtImport": {"visual": "2.4.0", "report": "3.0.0", "page": "2.0.0"}, "type": "SharedResources"},
            "customTheme": {"name": "theme.json", "reportVersionAtImport": {"visual": "2.4.0", "report": "3.0.0", "page": "2.0.0"}, "type": "RegisteredResources"}},
        "resourcePackages": [
            {"name": "SharedResources", "type": "SharedResources",
             "items": [{"name": "CY24SU10", "path": "BaseThemes/CY24SU10.json", "type": "BaseTheme"}]},
            {"name": "RegisteredResources", "type": "RegisteredResources",
             "items": [{"name": "theme.json", "path": "theme.json", "type": "CustomTheme"}]}],
        "settings": {"useStylableVisualContainerHeader": True, "exportDataMode": "AllowSummarized",
                     "defaultDrillFilterOtherVisuals": True, "allowChangeFilterTypes": True}}, indent=2), encoding="utf-8")
    (rp / "StaticResources" / "RegisteredResources" / "theme.json").write_text(json.dumps(theme_json(), indent=2), encoding="utf-8")
    (d / "pages" / "pages.json").write_text(json.dumps({
        "$schema": f"{SCHEMA}/pagesMetadata/1.0.0/schema.json",
        "pageOrder": [p.id for p in pages], "activePageName": pages[0].id}, indent=2), encoding="utf-8")
    for p in pages:
        pd_ = d / "pages" / p.id
        (pd_ / "visuals").mkdir(parents=True, exist_ok=True)
        (pd_ / "page.json").write_text(json.dumps({
            "$schema": f"{SCHEMA}/page/{V_PAGE}/schema.json", "name": p.id, "displayName": p.title,
            "displayOption": "FitToPage", "height": 720, "width": 1280,
            "objects": {"background": [{"properties": {"color": {"solid": {"color": lit(f"'{BG}'")}},
                                                       "transparency": lit("0D")}}]}}, indent=2), encoding="utf-8")
        for v in p.visuals:
            vd = pd_ / "visuals" / v["name"]
            vd.mkdir(exist_ok=True)
            (vd / "visual.json").write_text(json.dumps(v, indent=2, ensure_ascii=False), encoding="utf-8")
    return rp


# ============================================================================
README = """\
HOW TO OPEN
===========
1) Use Power BI Desktop (Windows), a recent version.
2) File > Options and settings > Options > Preview features. Turn ON:
      - Power BI Project (.pbip) save option
      - Store reports using enhanced metadata format (PBIR)   (if you see it)
   Then restart Power BI Desktop.
3) Open the file:  {name}.pbip
4) If it asks for the data folder: Transform data > Edit parameters > DataPath > paste the FOLDER path
   (it must end with a slash):
      {csv}
5) Home > Refresh.   Then File > Save as if you want a .pbix file.

IF THE REPORT DOES NOT OPEN (schema / version error)
====================================================
Versions change. Quick fix without the project (about 3 minutes):
  a) Get data > Blank query > Advanced editor > paste extras/power_query.m > Close & Apply.
  b) New measure for each line in extras/measures.dax.
  c) View > Themes > Browse for themes > extras/theme.json (colours and fonts).
  d) Build visuals: measures as Cards, {ymcol} on a Line chart, categories on Bar / Donut charts.
Send me the error message text and I will fix the version.

NOTES
=====
- All numbers use DAX measures (no automatic sums). Month names sort by Month No.
- The report is ADAPTIVE: pages, cards and chart types are chosen from your data (extras/analysis_summary.txt explains why).
- The same category + measure is never charted twice in the whole report.
- The Insights page shows findings from Step 2 + findings computed from the data. If your data changes, run Step 2 and Step 3 again.
- Top-10 charts use a DAX rank measure, so they follow the slicers.
"""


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


def choose_meta():
    """Returns (meta_path, project_name). Step 2 results are offered by project name."""
    found = projects_with(2, "*_meta.json")
    if found:
        print("\nProjects analyzed in Step 2 (newest first):")
        opts = [f"{p.name}      <- {rel(f[0])}" for p, f in found] + ["Browse for a *_meta.json file myself"]
        pick = ask_number("Which one do you want to build a dashboard for?", opts)
        if pick <= len(found):
            p, f = found[pick - 1]
            return f[0], p.name
    else:
        print("\n(No Step 2 results found yet. Run Step2_Analyze.py first, or browse for a *_meta.json file.)")
    f = browse(PROJECTS, "file", (".json",), "Pick the *_meta.json file:")
    return f, (f.parent.parent.name if f.parent.name == STEP_DIR[2] else f.stem)


def clean_name(s):
    return re.sub(r'[\\/:*?"<>|]+', "_", s).strip()


def rename_measures(ms, main, M, mapping):
    def rn(v):
        if isinstance(v, str):
            return mapping.get(v, v)
        if isinstance(v, list):
            return [rn(x) for x in v]
        if isinstance(v, tuple):
            return tuple(rn(x) for x in v)
        if isinstance(v, dict):
            return {rn(k): rn(x) for k, x in v.items()}
        return v
    sub = lambda e: re.sub(r"(?<![\w'\]])\[([^\]]+)\]", lambda mm: "[" + mapping.get(mm.group(1), mm.group(1)) + "]", e)
    return [(mapping.get(n, n), sub(e), f, fo) for n, e, f, fo in ms], mapping.get(main, main), rn(M)


PAGE_ORDER = ("overview", "breakdown", "measures", "trends", "details")


def build_model(all_meta, meta_path, name, out_base):
    """ONE Power BI project for the whole file: every sheet is a table, links between sheets are relationships."""
    global ENTITY, HDR_PREFIX, RECORDS_TITLE
    sheets, rels = all_meta["sheets"], all_meta.get("relationships", [])
    multi = len(sheets) > 1
    root = out_base / name
    if root.exists():
        shutil.rmtree(root)
    data_dir = root / "data"
    data_dir.mkdir(parents=True)
    (root / "extras").mkdir()
    for meta in sheets:
        src = Path(meta["clean_csv"])
        if not src.exists():
            src = meta_path.parent / src.name
        if not src.exists():
            raise FileNotFoundError(f"The clean CSV file was not found: {meta['clean_csv']}")
        shutil.copy2(src, data_dir / src.name)
        meta["_csv_name"] = src.name

    ctx = {}
    for meta in sheets:                               # pass 1a: what is every table (cheap, no charts yet)
        ENTITY = meta["table"]
        csv_dst = data_dir / meta["_csv_name"]
        ctx[meta["table"]] = {"meta": meta, "S": classify(meta, count_rows(csv_dst)), "prof": None, "csv": csv_dst}

    # ---- the page budget: charts only for tables with real numbers, at most MAX_PAGES pages for the whole report
    if multi:
        ranked = sorted(range(len(sheets)), key=lambda i: -table_rank(sheets[i], ctx[sheets[i]["table"]]["S"]))
        def chartable(i):
            S_ = ctx[sheets[i]["table"]]["S"]
            return bool(S_.measures) and (sheets[i].get("rows", 0) or 0) >= 8 and bool(S_.dt or S_.low or S_.high)
        analytic = [i for i in ranked if chartable(i)][:MAX_ANALYTIC]
        pool = [i for i in sorted(range(len(sheets)), key=lambda i: -(sheets[i].get("rows", 0) or 0)) if i not in analytic and (sheets[i].get("rows", 0) or 0) >= 3]
        spec_mode = not analytic
        spec_pages = pool[:MAX_PAGES - 2] if spec_mode else []          # summary + one explorer page per main table
        detail = (pool[len(spec_pages):len(spec_pages) + MAX_DETAIL] if spec_mode else pool[:MAX_DETAIL]) or (analytic[:1] if not spec_mode else [])
        used = list(dict.fromkeys(analytic + spec_pages + detail))
        used_names = {sheets[i]["table"] for i in used}
        for i in range(len(sheets)):
            if i not in used:
                (data_dir / sheets[i]["_csv_name"]).unlink(missing_ok=True)
        n_not_in_model = len(sheets) - len(used)
        rels = [r for r in rels if r["from_table"] in used_names and r["to_table"] in used_names]
        print(f"  Page budget: {len(analytic)} table(s) with numbers get charts, {len(spec_pages)} specification table(s) get an explorer page, "
              f"{len(detail)} table(s) go to the Details page, "
              f"{n_not_in_model} other table(s) stay in the Excel report / SQLite database only.")
    else:
        if ctx[sheets[0]["table"]]["S"].measures:
            analytic, detail, used, n_not_in_model, spec_pages = [0], [], [0], 0, []
        else:                                         # nothing can be added up (datasheet): Specification Explorer
            analytic, detail, used, n_not_in_model, spec_pages = [], [], [0], 0, [0]
            print("  No column can be added up: building the Specification Explorer (summary + interactive table pages).")

    for i in analytic:                                # pass 1b: profile the tables that will be charted
        meta = sheets[i]
        ENTITY = meta["table"]
        csv_dst = data_dir / meta["_csv_name"]
        S = ctx[meta["table"]]["S"]
        sn = meta.get("snapshot")
        if sn:
            tmp = root / "extras" / f"_{meta['table']}_latest.csv"
            nl = write_latest_csv(csv_dst, sn["key"], sn["time"], tmp)
            prof = profile_data(meta, S, tmp)
            if prof:
                prof["time"], prof["rows"] = None, nl
            tmp.unlink(missing_ok=True)
        else:
            prof = profile_data(meta, S, csv_dst)
        rank_dims(S, prof)
        ctx[meta["table"]]["prof"] = prof

    seen, built, tables, rename = set(), {}, [], {}
    bank, cross_pages, items = {}, [], []
    for n_, i in enumerate(analytic):                 # pass 2: measures + pages of the charted tables
        meta = sheets[i]
        tname = meta["table"]
        c = ctx[tname]
        S, prof = c["S"], c["prof"]
        ENTITY = tname
        sn = meta.get("snapshot")
        RECORDS_TITLE = f"{sn['key']} tracked" if sn else "Records"
        ms, main, M = build_snapshot_measures(meta, S, prof) if sn else build_measures(meta, S, prof)
        mapping = {n: f"{n} ({tname})" for n, *_ in ms if n.lower() in seen}   # same name in two tables -> renamed at the end
        ref = None
        for r in rels:
            if r["from_table"] == tname and ctx.get(r["to_table"], {}).get("S") and ctx[r["to_table"]]["S"].label:
                ref = (r["to_table"], ctx[r["to_table"]]["S"].label)
                break
        B = SnapshotBuilder(meta, S, prof, ms, main, M, ref) if sn else Builder(meta, S, prof, ms, main, M)
        label = meta.get("sheet_name", tname)
        pg = {}
        for pid in PAGE_ORDER:
            if multi and pid == "details":
                continue
            HDR_PREFIX = "" if (pid == "overview" or not multi) else f"{label} \u00b7 "
            pg[pid] = getattr(B, "page_" + pid)()
        HDR_PREFIX = ""
        for pid, p in list(pg.items()):
            if not p or not p.visuals:
                pg.pop(pid)
                continue
            if multi and not (n_ == 0 and pid == "overview"):
                p.id = f"{tname}_{pid}"
                p.title = f"{label}: " + p.title.replace("Executive ", "")
        bank[tname] = pg
        for r in rels:
            if r["from_table"] == tname and r["to_table"] in ctx and r["to_table"] in {sheets[j]["table"] for j in analytic}:
                D = ctx[r["to_table"]]
                cp = cross_page(B, r, D["meta"], D["S"], r["to_table"])
                if cp:
                    cp.id = f"cross_{tname}_{r['to_table']}"
                    cross_pages.append(cp)
        seen |= {mapping.get(x[0], x[0]).lower() for x in ms}
        rename.update({(tname, o): n for o, n in mapping.items()})
        items.append((label, tname, B, meta, "Data Quality Score"))
        built[tname] = (B, ms, main)
        tables.append((tname, meta, meta["_csv_name"], ms, mapping))
    for i in spec_pages + detail:                     # detail-only tables: in the model, no measures, no own charts
        if sheets[i]["table"] not in built and sheets[i]["table"] not in [t[0] for t in tables]:
            tables.append((sheets[i]["table"], sheets[i], sheets[i]["_csv_name"], [], {}))

    if multi or not analytic:
        names = [sheets[i]["table"] for i in analytic]
        cand = []
        if names:
            cand.append(bank[names[0]].get("overview"))
            cand += [bank[t].get("overview") for t in names[1:]]
            cand += cross_pages
            cand += [bank[names[0]].get(pid) for pid in ("breakdown", "measures", "trends")]
        else:
            cand.append(summary_page([sheets[i] for i in spec_pages], len(sheets) - len(spec_pages)))
            for k_, i in enumerate(spec_pages, 1):
                cand.append(spec_page(sheets[i].get("sheet_name", sheets[i]["table"]), sheets[i]["table"], sheets[i], f"spec{k_}"))
        cand = [p for p in cand if p and p.visuals]
        det_entries = [(sheets[i].get("sheet_name", sheets[i]["table"]), sheets[i]["table"], sheets[i]) for i in detail]
        det = details_combined(det_entries, n_not_in_model) if det_entries else None
        room = MAX_PAGES - (1 if det else 0) - (1 if items else 0)        # the last page is reserved for the key takeaways
        pages = cand[:room] + ([det] if det else [])
    else:
        t0 = sheets[0]["table"]
        pages = [bank[t0][pid] for pid in PAGE_ORDER if pid in bank[t0]]
    pages = recompose([p for p in pages if p and p.visuals])           # clean layout: 4 charts max, short titles, no repeats, no text
    last = final_insights_page(items, rels) if items else None
    if last:
        pages.append(last)
    apply_renames(pages, rename)
    tables = [(tn, mt, cn, rename_measures(ms, "", {}, mp)[0]) for tn, mt, cn, ms, mp in tables]

    tmdl_texts = []
    for tname, meta, csv_name, ms in tables:
        ENTITY = tname
        tmdl_texts.append(build_tmdl_table(meta, ms, csv_name))
    problems = validate([(t_[0], t_[1], t_[3]) for t_ in tables], pages, tmdl_texts)
    if problems:
        raise RuntimeError("Internal check failed, nothing was opened:\n  - " + "\n  - ".join(problems))
    write_semantic_model(root, name, tables, rels, data_dir)
    write_report(root, name, pages)
    (root / f"{name}.pbip").write_text(json.dumps({
        "$schema": "https://developer.microsoft.com/json-schemas/fabric/pbip/pbipProperties/1.0.0/schema.json",
        "version": "1.0", "artifacts": [{"report": {"path": f"{name}.Report"}}],
        "settings": {"enableAutoRecovery": True}}, indent=2), encoding="utf-8")
    (root / "extras" / "measures.dax").write_text(
        "\n\n".join(f"// table: {tn}\n{n} =\n{e}" for tn, _, _, ms in tables for n, e, _, _ in ms), encoding="utf-8")
    (root / "extras" / "power_query.m").write_text(
        "\n\n".join(f"// ---- table {tn} ----\n" + power_query_m(meta, (data_dir / csvn).resolve()) for tn, meta, csvn, _ in tables), encoding="utf-8")
    (root / "extras" / "theme.json").write_text(json.dumps(theme_json(), indent=2), encoding="utf-8")
    first = ctx[tables[0][0]]["S"]
    (root / "README.txt").write_text(README.format(name=name, csv=str(data_dir.resolve()) + os.sep, ymcol=first.ymcol or first.dt or "the date column"), encoding="utf-8")
    parts = []
    for tname, B_ms in built.items():
        B, ms, main = B_ms
        parts.append(f"=== {tname} ===\n" + analysis_summary(ctx[tname]["S"], ctx[tname]["prof"], main, pages if not multi else [p for p in pages if p.id.startswith(tname) or p.id in ("overview",)], B.findings)
                     + semantic_text(ctx[tname]["meta"]))
    if rels:
        parts.append("=== LINKS ===\n" + "\n".join(f"{r['from_table']}[{r['from_col']}] -> {r['to_table']}[{r['to_col']}]" for r in rels))
    (root / "extras" / "analysis_summary.txt").write_text("\n\n".join(parts), encoding="utf-8")
    return root, pages, tables, parts


def main():
    global PALETTE, NAVY
    ensure_folders()
    banner(f"STEP 3 of 3  -  POWER BI PROJECT BUILDER        (v{VERSION})")
    print(f"Workspace: {ROOT}")
    meta_path, project = choose_meta()
    all_meta = json.loads(meta_path.read_text(encoding="utf-8"))
    sheets = all_meta["sheets"]
    out_base = PROJECTS / project / STEP_DIR[3]
    print(f"\nInput file     : {meta_path}")
    print(f"Project folder : {rel(PROJECTS / project)}")
    print(f"Step 3 output  : {rel(out_base)}")
    print(f"Sheets in the model: {len(sheets)} -> ONE Power BI file" + (f", {len(all_meta.get('relationships', []))} link(s) between sheets" if len(sheets) > 1 else ""))
    for r in all_meta.get("relationships", []):
        print(f"  LINK: {r['from_table']}[{r['from_col']}]  ->  {r['to_table']}[{r['to_col']}]")
    for m in sheets:
        if m.get("snapshot"):
            print(f"  '{m['sheet_name']}' is a snapshot log: totals use the latest snapshot, growth uses the gain between snapshots.")

    theme_names = list(THEMES)
    PALETTE, NAVY = THEMES[theme_names[ask_number("Choose a colour theme:", theme_names) - 1]]
    name = clean_name(project)
    for m in sheets:
        m["title"] = project.replace("_", " ") + (f" - {m['sheet_name']}" if len(sheets) > 1 else "")
    print("\nReading your data and deciding what matters...")
    try:
        root, pages, tables, parts = build_model(all_meta, meta_path, name, out_base)
    except Exception as e:  # noqa: BLE001
        print(f"\nThe model could not be built: {e}")
        return
    nvis = sum(len(p.visuals) for p in pages)
    nms = sum(len(t_[3]) for t_ in tables)
    log_step(project, 3, [f"input : {meta_path}", f"tables: {', '.join(t_[0] for t_ in tables)}", f"output: {root / (name + '.pbip')}"])
    banner("STEP 3 DONE")
    print(f"  Tables in the model : {', '.join(t_[0] for t_ in tables)}")
    print(f"  Built               : {len(pages)} pages | {nvis} visuals | {nms} DAX measures")
    print(f"  Pages               : " + " | ".join(p.title for p in pages))
    print(f"  Step 3 output       : {out_base.resolve()}")
    print(f"\n  >>> OPEN WITH POWER BI DESKTOP : {(root / (name + '.pbip')).resolve()}")
    print("\n  Read README.txt next to it if you see any version message.")




def analysis_summary(S, prof, main, pages, findings):
    L = [f"Main measure: {main}"]
    L.append("Time axis: " + (S.tcol or "none (no usable date)"))
    L.append("Categories (strongest driver first): " + (", ".join(S.low + S.high) or "none"))
    if prof:
        for d in (S.low + S.high)[:4]:
            i = prof["dims"].get(d)
            if i and i.get("eta") is not None:
                L.append(f"  - {d}: explains {i['eta']:.0%} of the variation, {i['n']} values")
    if findings:
        L.append("\nSmart findings:")
        L += [f"  * {f}" for f in findings]
    L.append("\n\nPAGES")
    for p in pages:
        kinds = {}
        for v in p.visuals:
            kinds[v["visual"]["visualType"]] = kinds.get(v["visual"]["visualType"], 0) + 1
        L.append(f"  {p.title}: " + ", ".join(f"{n} {k}" for k, n in kinds.items()))
    return "\n".join(L)


if __name__ == "__main__":
    main()
