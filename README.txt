================================================================================
SMART END-TO-END BI PIPELINE (v8.1)
================================================================================
Author : Eng. Hesham Abdallah
Domain : Data Engineering | Automated ETL | Semantic Profiling | Power BI & Excel

--------------------------------------------------------------------------------
1. OVERVIEW
--------------------------------------------------------------------------------
Smart End-to-End BI Pipeline is a zero-hardcoding, domain-agnostic data
engineering and business intelligence system. It ingests raw, messy data from
Excel, CSV/TSV/JSON, multi-page PDFs (including complex engineering datasheets),
or live websites, understands the semantic meaning of every column BEFORE
performing any calculations, generates a live-formula Executive Excel Report
and a relational SQLite Database, and programmatically compiles a ready-to-open
Power BI Project (.pbip / TMDL / PBIR).

The system offers two execution modes:
  * Desktop GUI Mode (App_GUI.py):
    Zero-dependency tkinter window with Light/Dark theme switching, background
    threading, live console log streaming, and interactive pop-up dialogs.
  * CLI Console Mode (Step0_Setup.py -> Step3_PowerBI.py):
    Full interactive terminal workflow for automation and headless environments.

--------------------------------------------------------------------------------
2. KEY ARCHITECTURAL FEATURES
--------------------------------------------------------------------------------
[A] Intelligent Extraction (Step1_Extract.py & PDF_Tables.py)
  - Multi-Source Ingestion: Supports .xlsx/.xls/.xlsb, .csv/.tsv/.txt/.json,
    .pdf, and live web scraping (requests + BeautifulSoup/lxml).
  - Geometry-Aware PDF Table Reconstruction:
      * Fixes vertically rotated headers (e.g., Type(1) instead of )1(epyT).
      * Expands merged cells using real PDF bounding-box geometry.
      * Stitches multi-page tables seamlessly while stripping repeated headers.
      * Rejects non-table artifacts (pinout diagrams, schematics, split text).
  - Safe Type Preservation: Preserves leading zeros (00123, 0402), scientific
    lookalikes (1E5), and status labels (N/A, None, Unknown) as real text.

[B] Semantic Meaning Engine (Semantic_Engine.py & Step2_Analyze.py)
  - Zero-Hardcoding Classification: Distinguishes additive quantities/amounts
    (SUM) from unit prices/scores/percentages (AVERAGE/MEDIAN), alphanumeric
    codes (ORD-1000), quarters (Q1-2025), physical units (100nF -> Farads),
    and ranges (-40 to 85 -> Min/Max).
  - Snapshot Log Detection: Automatically identifies time-series snapshot logs
    where items repeat across timestamps, computing point-in-time totals
    (Is_Latest) and incremental deltas (Gained) instead of double-counting.
  - Wide-to-Long Reshaping (Unpivot): Automatically reshapes period columns
    (Jan 2026, Feb 2026...) including accounting parentheses (1,250.50) and
    Unicode dashes into normalized time-series tables.
  - Data Integrity Guards: Detects and isolates Grand Total rows, flags exact
    duplicates, detects derived columns (Total = Qty x Price), and discovers
    Many-to-One relationships across sheets.
  - Persistent Learning (learned_types.json): Remembers user confirmations.

[C] Compact Live-Formula Excel & SQLite Output (Excel_Report.py & Excel_Safe.py)
  - Executive Workbook (<project>_analysis.xlsx): Strictly capped at 3-5 sheets
    (Executive_&_Model, top data sheets, and Audit_&_Schema) with live SUMIFS,
    COUNTIFS, AVERAGEIF, and INDEX/MATCH formulas.
  - Large Dataset Protection: Automatically switches to precomputed KPIs and
    driver summaries when tables exceed 25,000 rows to keep Excel instant.
  - Formula & Text Safety: Prevents accidental formula corruption (= 2.0 to A)
    and suppresses green "Number stored as text" triangles on part numbers.
  - Relational SQLite Database (<project>.db): Exports all cleaned tables,
    indexes, relationships, and audit metadata into SQLite.

[D] Programmatic Power BI Project Builder (Step3_PowerBI.py)
  - Pure-Text PBIP Generation: Builds complete .SemanticModel (TMDL + Power
    Query M + DAX measures) and .Report (PBIR JSON visuals) without requiring
    Power BI Desktop to be open during generation.
  - Adaptive Layout & Chart Registry: Guarantees no duplicate charts, selects
    the optimal visual type automatically, and switches to an interactive
    Specification Explorer for unit-heterogeneous engineering datasheets.

--------------------------------------------------------------------------------
3. WORKSPACE STRUCTURE
--------------------------------------------------------------------------------
Smart End-to-End BI Pipeline/
  |-- Brain/

  |     |-- App_GUI.py              Modern Light/Dark desktop GUI wrapper
  |     |-- Step0_Setup.py          Environment, folder & dependency verifier
  |     |-- Step1_Extract.py        Multi-source extraction & header detection
  |     |-- Step2_Analyze.py        Semantic profiling, SQLite & Excel export
  |     |-- Step3_PowerBI.py        Programmatic Power BI (.pbip) compiler
  |     |-- Semantic_Engine.py      Column meaning & cross-check engine
  |     |-- PDF_Tables.py           Geometry-aware PDF table extractor
  |     |-- Excel_Report.py         Live-formula executive Excel builder
  |     |-- Excel_Safe.py           Formula & text-code protection utilities
  |     |-- semantic_knowledge.json Extensible domain vocabulary hints
  |
  |-- Raw_Data/                     Untouched source files (excel/csv/pdf/web)
  |-- Projects/                     Per-project outputs (1_Extract, 2_Analyze, 3_PowerBI)
  |-- README.txt                    Plain-text documentation (this file)

--------------------------------------------------------------------------------
4. QUICK START
--------------------------------------------------------------------------------
Prerequisites:
  * Python 3.9+ (tested on Python 3.13)
  * Power BI Desktop (Windows, recent version with PBIP/PBIR enabled)

Install Python dependencies:
  py -m pip install pandas numpy openpyxl pdfplumber requests beautifulsoup4 lxml xlrd

Option A - Run via Desktop GUI (Recommended):
  cd Brain
  py App_GUI.py
  (Tip: Create a Windows shortcut with target:
   pythonw "path\to\Brain\App_GUI.py" to launch without a console window.)

Option B - Run via CLI Console:
  cd Brain
  py Step0_Setup.py
  py Step1_Extract.py
  py Step2_Analyze.py
  py Step3_PowerBI.py

================================================================================
(c) 2026 Eng. Hesham Abdallah - Smart End-to-End BI Pipeline. All rights reserved.
================================================================================
