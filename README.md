# Smart End-to-End BI Pipeline

### From Raw, Messy Data to Intelligent Business Insights — Automatically.

**An intelligent, domain-agnostic Data Engineering & Business Intelligence system that transforms unstructured and heterogeneous data into structured datasets, executive Excel reports, relational databases, and fully generated Power BI projects.**

<p align="center">

  ![Python](https://img.shields.io/badge/Python-3.9%2B-3776AB?style=for-the-badge&logo=python&logoColor=white)
  ![Data Engineering](https://img.shields.io/badge/Data_Engineering-Automated-2496ED?style=for-the-badge)
  ![Power BI](https://img.shields.io/badge/Power_BI-PBIP%20%7C%20TMDL-F2C811?style=for-the-badge&logo=powerbi&logoColor=black)
  ![SQLite](https://img.shields.io/badge/Database-SQLite-003B57?style=for-the-badge&logo=sqlite&logoColor=white)
  ![Excel](https://img.shields.io/badge/Reports-Excel-217346?style=for-the-badge&logo=microsoftexcel&logoColor=white)

</p>

---

## Overview

Traditional data pipelines often rely on predefined schemas, hardcoded column names, and manual transformation rules.

**Smart End-to-End BI Pipeline takes a different approach.**

It analyzes the semantic meaning of data before performing calculations, allowing it to work across different domains without requiring predefined column mappings or domain-specific logic.

Feed it raw data from Excel, CSV, JSON, PDFs, or live websites, and it intelligently handles extraction, semantic profiling, data cleaning, transformation, relationship discovery, and report generation.

The result is a complete analytical environment containing:

- **Executive Excel Reports** with live formulas and automated summaries.
- **Relational SQLite Databases** with cleaned tables, indexes, and metadata.
- **Power BI Projects** generated programmatically using PBIP, TMDL, Power Query M, DAX, and PBIR.

All through an automated, multi-stage workflow.

## The Pipeline at a Glance

```mermaid
flowchart TD
    A["Raw Data Sources<br/>Excel · CSV · JSON · PDF · Web"] --> B["Step 1 — Intelligent Extraction"]
    B --> C["Step 2 — Semantic Analysis & Transformation"]
    C --> D["Cleaned & Structured Data"]
    D --> E["Executive Excel Report"]
    D --> F["Relational SQLite Database"]
    D --> G["Step 3 — Power BI Project Builder"]
    G --> H["PBIP · TMDL · DAX · Power Query M · PBIR"]

    style A fill:#1f2937,color:#fff,stroke:#64748b
    style B fill:#164e63,color:#fff,stroke:#22d3ee
    style C fill:#164e63,color:#fff,stroke:#22d3ee
    style D fill:#14532d,color:#fff,stroke:#4ade80
    style E fill:#713f12,color:#fff,stroke:#facc15
    style F fill:#713f12,color:#fff,stroke:#facc15
    style G fill:#713f12,color:#fff,stroke:#facc15
    style H fill:#1e3a8a,color:#fff,stroke:#60a5fa
```

## Core Capabilities

### 1. Intelligent Multi-Source Extraction

*Modules: `Step1_Extract.py`, `PDF_Tables.py`*

The pipeline accepts heterogeneous data sources and reconstructs usable datasets while preserving important information.

**Supported Sources**

- Excel: `.xlsx`, `.xls`, `.xlsb`
- Delimited files: `.csv`, `.tsv`, `.txt`
- Structured data: `.json`
- Documents: `.pdf`
- Live websites through HTTP requests and HTML parsing.

**Advanced PDF Table Reconstruction**

PDF extraction goes beyond basic text parsing:

- Corrects vertically rotated headers.
- Reconstructs merged cells using PDF bounding-box geometry.
- Stitches tables across multiple pages.
- Removes repeated page headers.
- Rejects non-table artifacts such as pinout diagrams, schematics, and fragmented text.

**Data Preservation**

Protects values that should remain text rather than being interpreted as numbers:

- Leading-zero identifiers: `00123`, `0402`
- Scientific-notation lookalikes: `1E5`
- Status labels: `N/A`, `None`, `Unknown`

---

### 2. Semantic Intelligence Engine

*Modules: `Semantic_Engine.py`, `Step2_Analyze.py`*

This is the analytical core of the system.

Instead of relying on column names alone, the engine examines data patterns and semantic meaning to determine how each field should be interpreted and analyzed.

**Zero-Hardcoding Semantic Classification**

Automatically distinguishes between:

| Data Pattern | Analytical Interpretation |
|---|---|
| Quantities and additive amounts | SUM |
| Unit prices, scores, and percentages | AVERAGE / MEDIAN |
| Alphanumeric identifiers | Text / Code |
| Quarter labels such as `Q1-2025` | Time Period |
| Physical units such as `100nF` | Normalized Engineering Units |
| Ranges such as `-40 to 85` | Minimum / Maximum |

**Snapshot & Time-Series Intelligence**

Detects repeated items across timestamped snapshots and distinguishes between:

- Latest point-in-time totals.
- Incremental changes between snapshots.
- Newly gained quantities without double-counting historical records.

**Automatic Wide-to-Long Transformation**

Recognizes period-based columns such as `Jan 2026`, `Feb 2026`, and transforms them into normalized time-series structures.

Handles accounting-style negative values, including `(1,250.50)`, and Unicode dash variations.

**Data Integrity & Relationship Discovery**

- Detects and isolates Grand Total rows.
- Identifies exact duplicate records.
- Detects derived columns such as `Total = Quantity × Price`.
- Discovers potential Many-to-One relationships across worksheets.
- Stores confirmed semantic decisions in `learned_types.json` for persistent learning.

---

### 3. Executive Excel & SQLite Generation

*Modules: `Excel_Report.py`, `Excel_Safe.py`*

Transforms analyzed data into compact, practical analytical outputs.

**Executive Excel Workbook**

Generates a workbook named:

`<project>_analysis.xlsx`

Designed to remain compact, with a strictly controlled structure of approximately 3–5 sheets:

- `Executive_&_Model`
- Selected top data sheets
- `Audit_&_Schema`

Uses live Excel formulas, including:

- `SUMIFS`
- `COUNTIFS`
- `AVERAGEIF`
- `INDEX/MATCH`

**Large Dataset Optimization**

For datasets exceeding 25,000 rows, the system switches to precomputed KPIs and driver summaries to avoid slow workbook calculations.

**Excel Data Safety**

- Protects formula-like text values from accidental formula interpretation.
- Preserves part numbers and identifiers as text.
- Suppresses unnecessary green "Number Stored as Text" warning indicators.

**Relational SQLite Database**

Generates:

`<project>.db`

Including cleaned datasets, database indexes, discovered relationships, and audit metadata.

---

### 4. Programmatic Power BI Project Builder

*Module: `Step3_PowerBI.py`*

One of the most distinctive capabilities of this project is its ability to generate a complete Power BI project programmatically.

Rather than manually creating reports inside Power BI Desktop, the pipeline builds the project files directly.

**Generated Components**

| Component | Technology |
|---|---|
| Project definition | PBIP |
| Semantic model | TMDL |
| Data transformations | Power Query M |
| Measures | DAX |
| Report definition | PBIR |
| Report visuals | JSON-based visual definitions |

**Adaptive Report Generation**

- Automatically selects suitable visual types based on the analyzed data.
- Uses a chart registry to prevent duplicate charts.
- Adapts report layouts to the available data.
- Provides an interactive Specification Explorer for engineering datasets containing heterogeneous physical units.

**Generated Power BI Dashboard**

A preview of the final dashboard generated by the pipeline:

![Generated Power BI Dashboard](docs/images/dashboard.jpg)

The generated Power BI project can be opened in Power BI Desktop without requiring Desktop to be running during the generation process.

---

## Execution Modes

The pipeline supports two execution modes.

### Desktop GUI Mode

*Entry point: `App_GUI.py`*

A desktop interface built with Python's built-in Tkinter library.

**Application Interface**

The main application interface, providing an entry point for running and managing the BI pipeline.

![Application Interface](docs/images/Step0.jpg)

Features include:

- Light and Dark themes.
- Background threading to keep the interface responsive.
- Live console log streaming.
- Interactive dialogs and user prompts.
- A simplified entry point for the entire pipeline.

### CLI Console Mode

*Entry point: `Step0_Setup.py`*

A sequential terminal-based workflow designed for interactive execution and headless environments.

Provides direct access to each pipeline stage.

---

## Project Architecture

```text
Smart End-to-End BI Pipeline/
│
├── Brain/
│   ├── App_GUI.py
│   ├── Step0_Setup.py
│   ├── Step1_Extract.py
│   ├── Step2_Analyze.py
│   ├── Step3_PowerBI.py
│   ├── Semantic_Engine.py
│   ├── PDF_Tables.py
│   ├── Excel_Report.py
│   ├── Excel_Safe.py
│   └── semantic_knowledge.json
│
├── Raw_Data/
│   └── Untouched source files
│
├── Projects/
│   └── Generated project outputs
│       ├── 1_Extract/
│       ├── 2_Analyze/
│       └── 3_PowerBI/
│
├── docs/
│   └── images/
│       ├── Step0.jpg
│       └── dashboard.jpg
│
└── README.md
```

| Directory / File | Responsibility |
|---|---|
| `Brain/` | Core pipeline modules and application logic |
| `Raw_Data/` | Original source files |
| `Projects/` | Generated outputs for individual projects |
| `docs/images/` | README screenshots and project previews |
| `Semantic_Engine.py` | Semantic classification and cross-checking |
| `PDF_Tables.py` | Geometry-aware PDF table reconstruction |
| `Excel_Report.py` | Executive Excel workbook generation |
| `Excel_Safe.py` | Excel formula and text preservation utilities |
| `semantic_knowledge.json` | Extensible semantic vocabulary |

---

## Getting Started

### Prerequisites

- Python 3.9 or later (tested with Python 3.13).
- Windows environment for the Power BI Desktop workflow.
- Recent Power BI Desktop version with PBIP/PBIR support enabled.

### 1. Install Dependencies

```bash
py -m pip install pandas numpy openpyxl pdfplumber requests beautifulsoup4 lxml xlrd
```

### 2. Choose Your Execution Mode

**Option A — Desktop GUI (Recommended)**

```bash
cd Brain
py App_GUI.py
```

For launching the GUI without opening a console window, create a Windows shortcut using:

```text
pythonw "path\to\Brain\App_GUI.py"
```

**Option B — CLI Console**

Run the pipeline stages sequentially:

```bash
cd Brain

py Step0_Setup.py
py Step1_Extract.py
py Step2_Analyze.py
py Step3_PowerBI.py
```

### 3. Provide Your Data

Place your original source files inside:

```text
Raw_Data/
```

Then follow the GUI prompts or CLI workflow to process your data.

### 4. Explore the Results

Generated project outputs are organized under:

```text
Projects/
```

Depending on the selected workflow, outputs include:

- Extracted and structured datasets.
- Analytical Excel workbooks.
- SQLite databases.
- Power BI project files.

---

## Technology Stack

| Technology | Role |
|---|---|
| Python | Core application and orchestration |
| Pandas & NumPy | Data processing and numerical analysis |
| OpenPyXL | Excel reading and workbook generation |
| PDFPlumber | PDF extraction and geometric analysis |
| Requests & BeautifulSoup | Web data extraction |
| SQLite | Relational data storage |
| Tkinter | Desktop GUI |
| Power Query M | Data transformation |
| DAX | Analytical measures |
| TMDL / PBIP / PBIR | Programmatic Power BI project generation |

---

## Design Philosophy

The project is built around four principles:

1. **Understand Before Calculating** — Semantic interpretation comes before aggregation and transformation.
2. **Minimize Hardcoding** — Avoid relying on fixed column names, predefined schemas, or domain-specific assumptions.
3. **Preserve Data Integrity** — Protect identifiers, detect inconsistencies, and maintain traceability throughout the pipeline.
4. **Automate the Entire Journey** — Move from raw source data to multiple analytical deliverables through one integrated workflow.

---

## Author

**Eng. Hesham Abdallah**

Data Engineering | Automated ETL | Semantic Profiling | Business Intelligence

---

<p align="center">

  **Smart End-to-End BI Pipeline v8.1**

  *Turning raw data into structured intelligence.*

  © 2026 Eng. Hesham Abdallah. All rights reserved.

</p>
