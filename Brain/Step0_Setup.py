#!/usr/bin/env python3
"""
Step0_Setup.py - STEP 0: prepare the workspace. Run it FIRST (and any time you like).

What it does
  1. Creates the folders next to the Brain folder (nothing is deleted, safe to run again):

        <your folder>/
          Brain/        <- this script + Step1_Extract.py + Step2_Analyze.py + Step3_PowerBI.py
                           + PDF_Tables.py + Semantic_Engine.py + Excel_Safe.py + Excel_Report.py   (helper modules, used automatically)
                           + App_GUI.py   (optional window: runs Step 0-3 with buttons instead of the console)
          Raw_Data/     <- put your ORIGINAL files here (they are never changed)
              excel/  csv/  pdf/  web/
          Projects/     <- results appear here, one folder per file:
              <file name>/1_Extract   2_Analyze   3_PowerBI

  2. Checks that Python and the needed libraries are installed, and offers to install what is missing.
  3. Checks that the three step scripts, the four helper modules (PDF_Tables.py, Semantic_Engine.py, Excel_Safe.py, Excel_Report.py)
     and the window App_GUI.py are in the Brain folder
     and that every file can be read by Python (no syntax error).

Run:  py Step0_Setup.py        (or open the window:  py App_GUI.py )
"""
import importlib
import subprocess
import sys
from pathlib import Path

try:
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
except Exception:  # noqa: BLE001
    pass

VERSION = "2.3"
BRAIN = Path(__file__).resolve().parent
ROOT = BRAIN.parent
RAW = ROOT / "Raw_Data"
RAW_SUB = [RAW / k for k in ("excel", "csv", "pdf", "web")]
PROJECTS = ROOT / "Projects"
SCRIPTS = ["Step1_Extract.py", "Step2_Analyze.py", "Step3_PowerBI.py"]
# helper modules the steps import (they must sit in the Brain folder next to the steps)
MODULES = [("PDF_Tables.py", "Step 1: reads tables from PDF files (joins tables that continue on the next page)"),
           ("Semantic_Engine.py", "Step 2: understands what every column MEANS (code, price, quantity, score ...) before any calculation"),
           ("Excel_Safe.py", "Step 1 + 2: Excel files that open without errors (no broken formulas, no green 'number as text' triangles)"),
           ("Excel_Report.py", "Step 2: builds the compact analysis workbook (_analysis.xlsx) with live formulas")]
# optional window that drives Steps 0-3 (the console scripts work without it)
GUI_FILES = [("App_GUI.py", "optional window: run Step 0-3 with buttons (py App_GUI.py). Needs tkinter, which is built into Python on Windows")]
# files the engine creates / updates by itself in the Brain folder (nothing to do by hand)
AUTO_FILES = [("semantic_knowledge.json", "words the engine uses as hints - you may edit it"),
              ("learned_types.json", "your answers to 'what is this column?' - remembered for next time")]

# (import name, pip name, what it is needed for)
REQUIRED = [("pandas", "pandas", "reading and cleaning data"),
            ("numpy", "numpy", "calculations"),
            ("openpyxl", "openpyxl", "reading / writing Excel files")]
OPTIONAL = [("pdfplumber", "pdfplumber", "tables and text from PDF files"),
            ("requests", "requests", "reading websites"),
            ("bs4", "beautifulsoup4", "reading websites"),
            ("lxml", "lxml", "faster / better website tables"),
            ("xlrd", "xlrd", "old .xls Excel files")]


def banner(text):
    print("\n" + "=" * 70)
    print(text)
    print("=" * 70)


def ask_number(question, options):
    print("\n" + question)
    for i, text in enumerate(options, 1):
        print(f"  {i}) {text}")
    while True:
        a = input("Type a number: ").strip()
        if a.isdigit() and 1 <= int(a) <= len(options):
            return int(a)
        print(f"Please type a number from 1 to {len(options)}.")


def have(mod):
    try:
        importlib.import_module(mod)
        return True
    except Exception:  # noqa: BLE001
        return False


def install(pkgs):
    print(f"\nInstalling: {', '.join(pkgs)} ...")
    r = subprocess.run([sys.executable, "-m", "pip", "install", *pkgs])
    if r.returncode != 0:
        print("\nThe installation did not finish (no internet?). You can run this yourself later:")
        print(f"   {Path(sys.executable).name} -m pip install {' '.join(pkgs)}")
    return r.returncode == 0


def main():
    banner(f"STEP 0  -  WORKSPACE SETUP        (v{VERSION})")
    print(f"Workspace folder : {ROOT}")
    print(f"Brain folder     : {BRAIN}")
    if BRAIN.name.lower() != "brain":
        print("\n  Note: this script is not inside a folder called 'Brain'. It works anyway, but the plan is:")
        print("        <your folder>/Brain/ (the 4 scripts) next to Raw_Data/ and Projects/.")

    banner("1) FOLDERS")
    for p in RAW_SUB + [PROJECTS]:
        existed = p.exists()
        p.mkdir(parents=True, exist_ok=True)
        print(f"  {'found  ' if existed else 'CREATED'}  {p.relative_to(ROOT)}")

    banner("2) PYTHON AND LIBRARIES")
    print(f"  Python {sys.version.split()[0]}" + ("" if sys.version_info >= (3, 9) else "   <- version 3.9 or newer is recommended"))
    missing_req = [(m, p, w) for m, p, w in REQUIRED if not have(m)]
    missing_opt = [(m, p, w) for m, p, w in OPTIONAL if not have(m)]
    for m, p, w in REQUIRED:
        print(f"  {'OK     ' if have(m) else 'MISSING'}  {p:16s} {w}  (required)")
    for m, p, w in OPTIONAL:
        print(f"  {'OK     ' if have(m) else 'missing'}  {p:16s} {w}  (optional)")
    print(f"  {'OK     ' if have('sqlite3') else 'MISSING'}  {'sqlite3':16s} the SQLite database written in Step 2  (built into Python, cannot be pip-installed)")
    if not have("sqlite3"):
        print("     -> reinstall Python from python.org (the standard installer includes sqlite3).")
    if missing_req and ask_number("Some REQUIRED libraries are missing. Install them now?", ["Yes, install", "No, I will do it myself"]) == 1:
        install([p for _, p, _ in missing_req])
    if missing_opt and ask_number("Install the OPTIONAL libraries too (PDF files, websites, old .xls)?", ["Yes, install", "No, skip"]) == 1:
        install([p for _, p, _ in missing_opt])

    banner("3) SCRIPTS AND HELPER MODULES")
    ok = True
    for s_ in SCRIPTS:
        here = (BRAIN / s_).exists()
        ok &= here
        print(f"  {'OK     ' if here else 'MISSING'}  {s_}")
    for m_, what in MODULES:
        here = (BRAIN / m_).exists()
        ok &= here
        print(f"  {'OK     ' if here else 'MISSING'}  {m_:20s} {what}")
    for g_, what in GUI_FILES:  # optional: a missing window never blocks the console way of working
        here = (BRAIN / g_).exists()
        print(f"  {'OK     ' if here else 'missing'}  {g_:20s} {what}")
    print(f"  {'OK     ' if have('tkinter') else 'missing'}  {'tkinter':20s} needed only for the window (App_GUI.py)")
    if not ok:
        print("\n  Put the missing file(s) inside the Brain folder. Without the helper modules the steps still run, but with the basic")
        print("  (older) understanding: PDF tables are not joined across pages and column meaning is guessed from names only.")
    print("\n  Checking that every file can be read by Python (syntax) ...")
    bad = []
    for f_ in ["Step0_Setup.py"] + SCRIPTS + [m for m, _ in MODULES] + [g for g, _ in GUI_FILES]:
        fp = BRAIN / f_
        if fp.exists():
            try:
                compile(fp.read_text(encoding="utf-8"), str(fp), "exec")
            except SyntaxError as e:  # noqa: BLE001
                bad.append(f_)
                print(f"  ERROR   {f_}: line {e.lineno}: {e.msg}")
    if not bad:
        print("  OK      no syntax errors")
    for f_, what in AUTO_FILES:
        print(f"  {'found  ' if (BRAIN / f_).exists() else 'created later'}  {f_:26s} {what}")

    banner("READY")
    print(f"""  1. Put your original files in:
        {RAW / 'excel'}     (Excel)
        {RAW / 'csv'}       (CSV / TSV / TXT / JSON)
        {RAW / 'pdf'}       (PDF)
     (websites need no file: paste the link in Step 1; it is logged in {RAW / 'web' / 'web_log.csv'})
  2. EITHER open the window (buttons, Light / Dark mode, questions as pop-ups):
        py App_GUI.py
     OR run the scripts in order in the console, from the Brain folder:
        py Step1_Extract.py     -> cleans the data, keeps ALL sheets (PDF tables are joined across pages)
        py Step2_Analyze.py     -> understands what every column MEANS, asks you only about unclear ones,
                                   analysis report + a SQLite database (<file name>.db)
        py Step3_PowerBI.py     -> builds ONE Power BI project (sums only quantities and money, averages the rest)
  3. Everything for a file lands in  Projects\\<file name>\\  (1_Extract, 2_Analyze, 3_PowerBI).""")
    if not ok or bad:
        print("\n  !! Something above is MISSING or has an ERROR - fix it before running the steps.")


if __name__ == "__main__":
    main()
