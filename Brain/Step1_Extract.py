#!/usr/bin/env python3
"""
Step1_Extract.py - STEP 1 of 3: get your data ready (Excel / CSV / PDF / website).

Run:  py Step1_Extract.py        (then answer every question by typing a NUMBER)

FOLDERS (created automatically the first time you run any step)
  <workspace>/
    Brain/          <- the 3 scripts live here (this file is inside it)
    Raw_Data/       <- your untouched source data (this script NEVER changes these files)
        excel/  csv/  pdf/  web/   (web/web_log.csv = every link you worked on)
    Projects/
        <file name>/            <- one folder per source file
            1_Extract/          <- output of THIS step
            2_Analyze/          <- output of Step 2
            3_PowerBI/          <- output of Step 3

OUTPUT OF THIS STEP
  Projects/<name>/1_Extract/<name>_ready.xlsx
  -> ONE Excel file that holds ALL the sheets (every sheet is cleaned: real header row found,
     empty rows/columns removed, repeated column names fixed; your values are NOT changed).
  -> This is the file Step 2 will pick up.

Needs:  py -m pip install pandas openpyxl pdfplumber requests beautifulsoup4
Optional (better web tables): py -m pip install lxml
"""
import collections
import csv
import io
import os
import re
import shutil
import string
import sys
from datetime import datetime
from pathlib import Path
from urllib.parse import urlparse, urljoin

import pandas as pd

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



# ----------------------------------------------------------------------------
# Menus (numbers only)
# ----------------------------------------------------------------------------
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
    """Walk through folders with numbers.  0 = go up.  A number = open that folder / pick that file.
    want = "file" or "folder".  exts = tuple of allowed file extensions (None = all files)."""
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
        rows = []  # (label, action, payload)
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


# ----------------------------------------------------------------------------
# Raw data helpers
# ----------------------------------------------------------------------------
EXCEL_EXT = (".xlsx", ".xlsm", ".xls", ".ods", ".xlsb")
CSV_EXT = (".csv", ".tsv", ".txt", ".json")


def register_raw(path, kind):
    """If the file is not already inside Raw_Data, copy it into the right Raw_Data sub-folder."""
    path = Path(path)
    try:
        path.resolve().relative_to(RAW.resolve())
        return path
    except ValueError:
        pass
    dest = RAW_SUB[kind] / path.name
    if not dest.exists():
        shutil.copy2(path, dest)
        print(f"  (a copy of your file was saved in {rel(RAW_SUB[kind])} so Raw_Data keeps a record)")
    return path


def pick_raw_file(kind):
    exts = {"excel": EXCEL_EXT, "csv": CSV_EXT, "pdf": (".pdf",)}[kind]
    folder = RAW_SUB[kind]
    if not any(p.suffix.lower() in exts for p in folder.glob("*")):
        print(f"\n(There are no files in {rel(folder)} yet. Put your files there and run again,\n"
              " or use the numbers below to browse to another folder.)")
    p = browse(folder, "file", exts, f"Pick your {kind.upper()} file:")
    return register_raw(p, kind)


def log_web(url, what, project, status):
    p = RAW_SUB["web"] / "web_log.csv"
    new = not p.exists()
    with open(p, "a", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f)
        if new:
            w.writerow(["date_time", "url", "what_was_extracted", "project_folder", "status"])
        w.writerow([datetime.now().strftime("%Y-%m-%d %H:%M:%S"), url, what, project, status])


# ----------------------------------------------------------------------------
# Helpers
# ----------------------------------------------------------------------------
def safe_name(s, n=80):
    return re.sub(r"[^\w\-.]+", "_", s)[:n].strip("_") or "output"


def sheet_label(label, used):
    """Excel sheet name: max 31 characters, no special characters, unique."""
    base = re.sub(r"[\[\]:*?/\\]", "_", str(label)).strip()[:31] or "Sheet"
    name, k = base, 2
    while name.lower() in used:
        suffix = f"_{k}"
        name = base[:31 - len(suffix)] + suffix
        k += 1
    used.add(name.lower())
    return name


def clean_table(rows):
    """List of rows -> DataFrame. Values are NOT changed."""
    rows = [r for r in rows if r and any(c not in (None, "") for c in r)]
    if len(rows) < 2:
        return pd.DataFrame(rows)
    width = max(len(r) for r in rows)
    rows = [list(r) + [None] * (width - len(r)) for r in rows]
    header = [str(h).strip() if h not in (None, "") else f"col_{i + 1}" for i, h in enumerate(rows[0])]
    seen = {}
    for i, h in enumerate(header):
        if h in seen:
            seen[h] += 1
            header[i] = f"{h}_{seen[h]}"
        else:
            seen[h] = 0
    looks_like_header = sum(isinstance(c, str) and c.strip() != "" for c in rows[0]) >= width * 0.6
    if looks_like_header:
        return pd.DataFrame(rows[1:], columns=header)
    return pd.DataFrame(rows, columns=[f"col_{i + 1}" for i in range(width)])


def offer_combine(sheets, auto_join=False):
    """Sheets that have exactly the same columns may be one report split in parts. Offer to join them."""
    groups = {}
    for label, df in sheets:
        groups.setdefault(tuple(df.columns), []).append((label, df))
    multi = [g for g in groups.values() if len(g) > 1]
    if not multi or not auto_join:  # Excel/CSV sheets are NEVER joined without you knowing: they stay separate
        return sheets
    pick = 3  # PDF / website: tables with the same columns are parts of one table -> joined (every row is kept)
    print("\nTables with exactly the same columns were joined into one sheet (every row is kept):")
    for i, g in enumerate(multi, 1):
        print(f"  Combined_{i}: " + ", ".join(l for l, _ in g[:6]) + (" ..." if len(g) > 6 else ""))
    joined = {}
    for i, g in enumerate(multi, 1):
        df = pd.concat([d for _, d in g], ignore_index=True)
        joined[tuple(g[0][1].columns)] = (f"Combined_{i}", df)
    out, done = [], set()
    for label, df in sheets:
        key = tuple(df.columns)
        if key in joined and pick == 3:
            if key not in done:
                out.append(joined[key])
                done.add(key)
            continue
        out.append((label, df))
    if pick == 2:
        out += list(joined.values())
    return out


# ----------------------------------------------------------------------------
# PDF
# ----------------------------------------------------------------------------
def extract_pdf(path, mode, out_dir, use_ocr):
    try:
        import pdfplumber
    except ImportError:
        sys.exit("Missing library. Run:  py -m pip install pdfplumber")

    name = safe_name(Path(path).stem)
    data, side, texts = [], [], []
    new_tables = False
    if mode in ("tables", "all"):
        try:
            from PDF_Tables import extract_pdf_tables
            data, rep = extract_pdf_tables(path)
            new_tables = True
            (out_dir / f"{name}_pdf_report.txt").write_text("\n".join(rep), encoding="utf-8")
            print("  PDF table report (full list saved in " + f"{name}_pdf_report.txt" + "):")
            for line in rep[:8]:
                print("   - " + line[:200])
            if len(rep) > 8:
                print(f"   ... and {len(rep) - 8} more line(s)")
        except ImportError:
            print("  (PDF_Tables.py not found in the Brain folder: using the basic table reader)")
    with pdfplumber.open(path) as pdf:
        print(f"PDF has {len(pdf.pages)} page(s). Working...")
        for pno, page in enumerate(pdf.pages, 1):
            if mode in ("tables", "all") and not new_tables:
                found = page.extract_tables()
                if not found:
                    found = page.extract_tables({"vertical_strategy": "text", "horizontal_strategy": "text"})
                    found = [t for t in found if t and len(t) > 2 and max(len(r) for r in t) > 1]
                for ti, t in enumerate(found, 1):
                    df = clean_table(t)
                    if not df.empty:
                        data.append((f"page{pno}_table{ti}", df))
            if mode in ("text", "all"):
                txt = page.extract_text() or ""
                if not txt.strip() and use_ocr:
                    txt = ocr_page(path, pno)
                texts.append({"page": pno, "text": txt})
    if mode in ("tables", "all"):
        print(f"  Found {len(data)} table(s).")
    if mode in ("text", "all"):
        side.append(("text_by_page", pd.DataFrame(texts)))
        (out_dir / f"{name}_fulltext.txt").write_text(
            "\n\n".join(f"--- Page {t['page']} ---\n{t['text']}" for t in texts), encoding="utf-8")
        print(f"  Saved text of {len(texts)} page(s).")
    if mode == "images":
        extract_pdf_images(path, out_dir)
    return data, side


def ocr_page(path, pno):
    try:
        import pytesseract
        from pdf2image import convert_from_path
        img = convert_from_path(path, first_page=pno, last_page=pno, dpi=250)[0]
        return pytesseract.image_to_string(img, lang="eng+ara")
    except Exception as e:  # noqa: BLE001
        return f"[OCR failed: {e}]"


def extract_pdf_images(path, out_dir):
    try:
        import fitz
    except ImportError:
        print("  To extract images run:  py -m pip install pymupdf")
        return
    img_dir = out_dir / "images"
    img_dir.mkdir(parents=True, exist_ok=True)
    doc, n = fitz.open(path), 0
    for pno, page in enumerate(doc, 1):
        for img in page.get_images(full=True):
            pix = fitz.Pixmap(doc, img[0])
            if pix.n > 4:
                pix = fitz.Pixmap(fitz.csRGB, pix)
            pix.save(img_dir / f"page{pno}_{img[0]}.png")
            n += 1
    print(f"  Saved {n} image(s) in: {rel(img_dir)}")


# ----------------------------------------------------------------------------
# Website
# ----------------------------------------------------------------------------
HEADERS = {"User-Agent": "Mozilla/5.0 (compatible; DataExtractor/1.0)"}


def make_soup(html):
    from bs4 import BeautifulSoup
    try:
        return BeautifulSoup(html, "lxml")
    except Exception:  # lxml is not installed -> use Python's built-in parser
        return BeautifulSoup(html, "html.parser")


def web_tables(html, soup):
    """Try pandas first. If it cannot run (for example no lxml), read tables by hand."""
    try:
        out = []
        for i, df in enumerate(pd.read_html(io.StringIO(html), converters=collections.defaultdict(lambda: str)), 1):
            if isinstance(df.columns, pd.MultiIndex):
                df.columns = [" | ".join(str(x) for x in c if "Unnamed" not in str(x)) for c in df.columns]
            out.append((f"table_{i}", df))
        return out
    except Exception:  # noqa: BLE001
        out = []
        for i, t in enumerate(soup.find_all("table"), 1):
            rows = [[c.get_text(" ", strip=True) for c in tr.find_all(["th", "td"])] for tr in t.find_all("tr")]
            df = clean_table(rows)
            if not df.empty:
                out.append((f"table_{i}", df))
        return out


def extract_web(url, mode, out_dir, selector):
    try:
        import requests
        from bs4 import BeautifulSoup  # noqa: F401
    except ImportError:
        sys.exit("Missing library. Run:  py -m pip install requests beautifulsoup4")

    print("Downloading the page...")
    r = requests.get(url, headers=HEADERS, timeout=30)
    r.raise_for_status()
    if r.encoding in (None, "ISO-8859-1"):
        r.encoding = r.apparent_encoding
    html = r.text
    soup = make_soup(html)
    name = safe_name(urlparse(url).netloc + urlparse(url).path)
    data, side = [], []

    if mode in ("tables", "all"):
        data += web_tables(html, soup)
        print(f"  Found {len(data)} table(s).")
    if mode == "selector" and selector:
        rows = [{"text": el.get_text(" ", strip=True), "href": el.get("href"), "src": el.get("src")}
                for el in soup.select(selector)]
        data.append(("selector", pd.DataFrame(rows)))
        print(f"  Found {len(rows)} item(s) for '{selector}'.")
    if mode in ("text", "all"):
        for t in soup(["script", "style", "noscript"]):
            t.decompose()
        parts = [{"tag": el.name, "text": el.get_text(" ", strip=True)}
                 for el in soup.find_all(["h1", "h2", "h3", "h4", "p", "li"]) if el.get_text(strip=True)]
        side.append(("text_items", pd.DataFrame(parts)))
        (out_dir / f"{name}_fulltext.txt").write_text(soup.get_text("\n", strip=True), encoding="utf-8")
        print(f"  Saved {len(parts)} text item(s).")
    if mode in ("links", "all"):
        links = [{"text": a.get_text(" ", strip=True), "href": urljoin(url, a["href"])}
                 for a in soup.find_all("a", href=True)]
        side.append(("links", pd.DataFrame(links).drop_duplicates()))
        print(f"  Saved {len(links)} link(s).")
    return data, side


# ----------------------------------------------------------------------------
# Your own file (Excel / CSV / TSV / TXT / JSON)  ->  ALL sheets are kept
# ----------------------------------------------------------------------------
def read_text_raw(path):
    """CSV / TSV / TXT -> raw table (no header yet). Detects encoding and separator."""
    raw = Path(path).read_bytes()
    text = None
    for enc in ("utf-8-sig", "utf-8", "cp1256", "cp1252", "latin-1"):
        try:
            text = raw.decode(enc)
            break
        except UnicodeDecodeError:
            continue
    try:
        delim = csv.Sniffer().sniff(text[:20000], delimiters=",;\t|").delimiter
    except Exception:  # noqa: BLE001
        delim = "\t" if str(path).lower().endswith(".tsv") else ","
    return pd.read_csv(io.StringIO(text), sep=delim, header=None, dtype=object, keep_default_na=False,
                       na_values=EXCEL_NA_VALUES)


TRULY_EMPTY = {"", "nan", "null"}                  # read_csv / read_excel are told NOT to turn 'N/A' / 'None' into NaN
EXCEL_NA_VALUES = ["", "nan", "NaN", "NAN", "null", "NULL", "Null"]


def tidy_raw(raw, notes):
    """Raw table -> table with the real header. Values are only trimmed, never changed."""
    raw = raw.copy()
    for c in raw.columns:
        raw[c] = raw[c].map(lambda v: v.strip() if isinstance(v, str) else v)
    raw = raw.replace(r"^\s*$", None, regex=True)
    # ONLY truly empty markers become empty cells. Real status words such as 'N/A', 'None', 'Unknown' are kept exactly as written:
    # the meaning engine decides later (a status column keeps them as real labels, a number column treats them as missing).
    raw = raw.apply(lambda col: col.map(lambda v: None if isinstance(v, str) and v.lower() in TRULY_EMPTY else v))
    n_rows = int(raw.isna().all(axis=1).sum())
    n_cols = int(raw.isna().all(axis=0).sum())
    raw = raw.dropna(how="all").dropna(axis=1, how="all").reset_index(drop=True)
    if n_rows or n_cols:
        notes.append(f"removed {n_rows} empty row(s) and {n_cols} empty column(s)")
    if raw.empty:
        return pd.DataFrame()
    width = raw.notna().sum(axis=1).max()
    hdr = 0
    for i in range(min(30, len(raw))):
        row = raw.iloc[i]
        filled = row.notna().sum()
        strs = sum(isinstance(v, str) and not re.fullmatch(r"[\d.,\-\s%]+", v) for v in row)
        if filled >= 0.6 * width and strs >= 0.7 * filled:
            hdr = i
            break
    if hdr:
        notes.append(f"skipped {hdr} title row(s) above the table")
    names, seen = [], {}
    for i, h in enumerate(raw.iloc[hdr].tolist()):
        h = re.sub(r"\s+", " ", str(h)).strip() if pd.notna(h) else f"Column {i + 1}"
        if h in seen:
            seen[h] += 1
            notes.append(f"renamed repeated column '{h}'")
            h = f"{h} {seen[h]}"
        else:
            seen[h] = 1
        names.append(h)
    df = raw.iloc[hdr + 1:].reset_index(drop=True)
    df.columns = names
    return df


def extract_file(path):
    path = Path(path)
    ext = path.suffix.lower()
    name = safe_name(path.stem)
    raws = []
    if ext in (".csv", ".tsv", ".txt"):
        raws.append((name, read_text_raw(path)))
    elif ext == ".json":
        import json
        df = pd.json_normalize(json.loads(path.read_text(encoding="utf-8"))).astype(object)
        raws.append((name, pd.concat([pd.DataFrame([df.columns], columns=df.columns), df], ignore_index=True)))
    else:
        try:
            sheets = pd.read_excel(path, sheet_name=None, header=None, dtype=object,
                                   keep_default_na=False, na_values=EXCEL_NA_VALUES)
        except ImportError as e:
            sys.exit(f"Missing library for this Excel type: {e}. For .xls run: py -m pip install xlrd ; "
                     "for .xlsb run: py -m pip install pyxlsb")
        print(f"Excel file has {len(sheets)} sheet(s) - ALL of them will be processed.")
        raws = [(str(sh), raw) for sh, raw in sheets.items()]

    tables = []
    for label, raw in raws:
        notes = []
        df = tidy_raw(raw, notes)
        if df.empty or df.shape[1] < 1:
            print(f"  Skipped sheet '{label}' (it is empty).")
            continue
        print(f"  Sheet '{label}': {len(df):,} rows x {df.shape[1]} columns" + (f"  ({'; '.join(notes)})" if notes else ""))
        tables.append((label, df))
    if not tables:
        print("  No data found in the file.")
    return tables, []


# ----------------------------------------------------------------------------
# Save: ONE ready file with all the sheets
# ----------------------------------------------------------------------------
XLSX_MAX_ROWS = 1_048_575


def write_workbook(sheets, path):
    """Writes the sheets as Excel. A text like '= 2.0 to A' is stored as TEXT (otherwise Excel reports a corrupt file),
    and codes / numbers kept as text get no green 'number stored as text' triangle (see Excel_Safe.py)."""
    used = set()
    with pd.ExcelWriter(path, engine="openpyxl") as xw:
        for label, df in sheets:
            df.to_excel(xw, sheet_name=sheet_label(label, used), index=False)
        try:
            import Excel_Safe as ES
            ES.protect_text_cells(xw.book)
        except ImportError:                      # basic protection even without the helper module
            for ws in xw.book.worksheets:
                for row in ws.iter_rows():
                    for c in row:
                        if c.data_type == "f":
                            c.data_type = "s"
    try:
        ES.hide_text_number_warnings(path)
    except NameError:
        pass


def save_outputs(data, side, name, out_dir, auto_join=False):
    """Returns the ready file path (or None) and prints what was saved."""
    ready = None
    if data:
        data = offer_combine(data, auto_join) if len(data) > 1 else data
        too_big = [(l, d) for l, d in data if len(d) > XLSX_MAX_ROWS]
        fits = [(l, d) for l, d in data if len(d) <= XLSX_MAX_ROWS]
        if too_big and not fits and len(too_big) == 1:
            ready = out_dir / f"{name}_ready.csv"
            too_big[0][1].to_csv(ready, index=False, encoding="utf-8-sig")
            print("  (the table is bigger than Excel's row limit, so it was saved as CSV)")
        else:
            for l, d in too_big:
                p = out_dir / f"{name}_ready__{safe_name(l, 40)}.csv"
                d.to_csv(p, index=False, encoding="utf-8-sig")
                print(f"  WARNING: sheet '{l}' has more rows than Excel allows. Saved separately as CSV: {rel(p)}")
            if fits:
                ready = out_dir / f"{name}_ready.xlsx"
                write_workbook(fits, ready)
        print("\n  Sheets inside the ready file:")
        for i, (l, d) in enumerate(data, 1):
            print(f"    {i}) {l}   ({len(d):,} rows x {d.shape[1]} columns)")
    if side:
        extras = out_dir / f"{name}_text_links.xlsx"
        write_workbook(side, extras)
        print(f"  Extra (text / links) saved in: {rel(extras)}   (not used by Step 2)")
    return ready


# ----------------------------------------------------------------------------
# Main
# ----------------------------------------------------------------------------
def run_once():
    banner(f"STEP 1 of 3  -  EXTRACT DATA        (v{VERSION})")
    print(f"Workspace: {ROOT}")
    kind = ask_number("Where does your data come from?", [
        f"Excel file                    (looks in {rel(RAW_SUB['excel'])})",
        f"CSV / TSV / TXT / JSON file   (looks in {rel(RAW_SUB['csv'])})",
        f"PDF file                      (looks in {rel(RAW_SUB['pdf'])})",
        "A website                     (you paste the link)"])

    selector, use_ocr, source, mode = None, False, None, "file"
    if kind in (1, 2):
        source = pick_raw_file("excel" if kind == 1 else "csv")
        name = safe_name(Path(source).stem)
    elif kind == 3:
        source = pick_raw_file("pdf")
        name = safe_name(Path(source).stem)
        choice = ask_number("What do you want to extract?", ["Tables", "Text", "Tables and text", "Images"])
        mode = {1: "tables", 2: "text", 3: "all", 4: "images"}[choice]
        if mode in ("text", "all"):
            use_ocr = ask_number("If a page is a scanned picture, try OCR (reads text from images)?", ["No", "Yes"]) == 2
    else:
        while True:
            source = ask_text("\nPaste the website link (must start with http:// or https://): ")
            if source.lower().startswith(("http://", "https://")):
                break
            print("The link must start with http:// or https://. Try again.")
        name = safe_name(urlparse(source).netloc + urlparse(source).path, 60)
        choice = ask_number("What do you want to extract?",
                            ["Tables", "Text", "Links", "Everything (tables, text, links)",
                             "Custom items (advanced, uses a CSS selector)"])
        mode = {1: "tables", 2: "text", 3: "links", 4: "all", 5: "selector"}[choice]
        if mode == "selector":
            selector = ask_text("Enter the CSS selector (example: div.product h2): ")

    out_dir = PROJECTS / name / STEP_DIR[1]
    out_dir.mkdir(parents=True, exist_ok=True)
    print(f"\nProject folder : {rel(PROJECTS / name)}")
    print(f"Step 1 output  : {rel(out_dir)}")
    print("\nWorking...")
    try:
        if kind == 3:
            data, side = extract_pdf(source, mode, out_dir, use_ocr)
        elif kind in (1, 2):
            data, side = extract_file(source)
        else:
            data, side = extract_web(source, mode, out_dir, selector)
        ready = save_outputs(data, side, name, out_dir, kind == 4)
    except SystemExit:
        raise
    except Exception as e:  # noqa: BLE001
        print(f"\nSomething went wrong: {e}")
        if kind == 4:
            log_web(source, mode, name, f"FAILED: {e}")
        return
    if kind == 4:
        log_web(source, mode, name, "OK")
        print(f"  Link recorded in: {rel(RAW_SUB['web'] / 'web_log.csv')}")

    log_step(name, 1, [f"input : {source}"] + ([f"output: {ready}"] if ready else ["output: (no table data)"]))
    banner("STEP 1 DONE")
    print(f"  Project folder : {PROJECTS / name}")
    print(f"  Step 1 output  : {out_dir}")
    if ready:
        print(f"\n  >>> FILE FOR STEP 2 : {ready}")
        print("  Next: run   py Step2_Analyze.py   (it will offer this project by name)")
    else:
        print("\n  No table data was produced, so there is nothing to send to Step 2 from this run.")


def main():
    ensure_folders()
    while True:
        run_once()
        if ask_number("What now?", ["Extract from another source", "Exit"]) == 2:
            break
    print("Bye!")


if __name__ == "__main__":
    main()
