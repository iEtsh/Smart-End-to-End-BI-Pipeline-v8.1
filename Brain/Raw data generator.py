#!/usr/bin/env python3
"""
generate_stress_tests.py - Generates 5 diverse stress-test datasets inside Raw_Data/
Run once: py generate_stress_tests.py
"""
import random
from pathlib import Path
import numpy as np
import pandas as pd

ROOT = Path(__file__).resolve().parent.parent
RAW = ROOT / "Raw_Data"
for sub in ("excel", "csv", "pdf"):
    (RAW / sub).mkdir(parents=True, exist_ok=True)

random.seed(42)
np.random.seed(42)


# 1. Multi-sheet Sales Excel (Relationships + Derived Col + Total Row + Duplicates + Case Variants)
def make_sales_excel():
    customers = pd.DataFrame({
        "customer_id": ["CUST-001", "CUST-002", "CUST-003", "CUST-004", "CUST-005"],
        "customer_name": ["Acme Corp", "Globex Inc", "Soylent Ltd", "Initech", "Umbrella Co"],
        "region": ["Cairo", "Alexandria", "Giza", "Mansoura", "Aswan"],
        "tier": ["Gold", "Silver", "Gold", "Bronze", "Platinum"],
    })
    products = pd.DataFrame({
        "product_code": ["PRD-10", "PRD-20", "PRD-30", "PRD-40"],
        "product_name": ["Industrial Sensor", "PLC Controller", "Servo Motor", "Power Supply 24V"],
        "category": ["Sensors", "Automation", "Motion", "Power"],
        "unit_price": [150.0, 850.0, 420.0, 95.0],
    })
    n = 120
    cust_ids = np.random.choice(customers["customer_id"], n)
    prod_codes = np.random.choice(products["product_code"], n)
    price_map = dict(zip(products["product_code"], products["unit_price"]))
    qtys = np.random.randint(1, 25, n)
    prices = [price_map[p] for p in prod_codes]
    totals = [round(q * p, 2) for q, p in zip(qtys, prices)]
    dates = pd.date_range("2025-01-01", "2026-06-30", periods=n).strftime("%Y-%m-%d")
    channels = np.random.choice(["Online", "online", "ONLINE", "Direct Sales", "direct sales", "Partner"], n)

    orders = pd.DataFrame({
        "order_id": [f"ORD-{1000 + i}" for i in range(n)],
        "order_date": dates,
        "customer_id": cust_ids,
        "product_code": prod_codes,
        "sales_channel": channels,
        "qty": qtys,
        "unit_price": prices,
        "total_amount": totals,
    })
    orders = pd.concat([orders, orders.iloc[:3]], ignore_index=True)
    total_row = pd.DataFrame([{
        "order_id": "Grand Total", "order_date": None, "customer_id": None, "product_code": None,
        "sales_channel": None, "qty": orders["qty"].sum(), "unit_price": None,
        "total_amount": orders["total_amount"].sum(),
    }])
    orders = pd.concat([orders, total_row], ignore_index=True)

    out = RAW / "excel" / "Sales_MultiSheet_Test.xlsx"
    with pd.ExcelWriter(out, engine="openpyxl") as xw:
        pd.DataFrame([["Company Sales Report 2025-2026"], ["Generated Automatically"]]).to_excel(
            xw, sheet_name="Orders", index=False, header=False
        )
        orders.to_excel(xw, sheet_name="Orders", index=False, startrow=3)
        customers.to_excel(xw, sheet_name="Customers", index=False)
        products.to_excel(xw, sheet_name="Products", index=False)
    print(f"[OK] Created: {out}")


# 2. Wide Financial Budget Excel (Months as Columns + Parentheses Negatives + Unicode Minus)
def make_wide_budget():
    depts = ["Engineering", "Marketing", "Operations", "Sales", "HR", "IT Infrastructure"]
    items = ["Salaries", "Cloud Hosting", "Equipment", "Travel", "Software Licenses", "Training"]
    rows = []
    for d in depts:
        for it in items:
            row = {"Department": d, "Expense_Item": it}
            for m in ["Jan 2026", "Feb 2026", "Mar 2026", "Apr 2026", "May 2026", "Jun 2026"]:
                val = round(random.uniform(-1500, 18000), 2)
                if val < 0:
                    row[m] = f"({abs(val):,.2f})" if random.random() > 0.5 else f"\u2013{abs(val):.2f}"
                else:
                    row[m] = f"${val:,.2f}"
            rows.append(row)
    out = RAW / "excel" / "Budget_Wide_Table.xlsx"
    pd.DataFrame(rows).to_excel(out, index=False)
    print(f"[OK] Created: {out}")


# 3. Electronics BOM CSV (Leading Zeros + Scientific Lookalikes + Units + Ranges + RefDes)
def make_bom_csv():
    n = 80
    df = pd.DataFrame({
        "Part_ID": [f"{i:05d}" for i in range(1, n + 1)],
        "MPN": [random.choice(["04025A101JAT2A", "0805B104K500NT", "1E5X99", "00123-REV2", "STM32F103C8T6"]) for _ in range(n)],
        "Manufacturer": [random.choice(["Murata", "Murata Manufacturing", "TDK", "Yageo", "Texas Instruments", "TI"]) for _ in range(n)],
        "Capacitance": [random.choice(["100nF", "4.7uF", "10pF", "220nF", "1uF"]) for _ in range(n)],
        "Operating_Temp": [random.choice(["-40 to 85", "-55 to 125", "0 to 70"]) for _ in range(n)],
        "Ref_Designators": ["R1, R2, R3" if i % 3 == 0 else ("C1-C4" if i % 3 == 1 else "U1") for i in range(n)],
        "Qty_Per_Board": [3 if i % 3 == 0 else (4 if i % 3 == 1 else 1) for i in range(n)],
        "Unit_Cost": [round(random.uniform(0.02, 4.5), 3) for _ in range(n)],
        "Lifecycle_Status": [random.choice(["Active", "NRND", "Obsolete", "Unknown", "N/A"]) for _ in range(n)],
    })
    out = RAW / "csv" / "Electronics_BOM_Test.csv"
    df.to_csv(out, index=False, encoding="utf-8-sig")
    print(f"[OK] Created: {out}")


# 4. Big Data 55,000 Rows CSV (Performance & Threshold Stress Test)
def make_big_csv():
    n = 55000
    dates = pd.date_range("2024-01-01", "2026-11-01", freq="25min")[:n]
    df = pd.DataFrame({
        "txn_id": np.arange(1, n + 1),
        "timestamp": dates.strftime("%Y-%m-%dT%H:%M:%S+00:00"),
        "branch": np.random.choice(["Cairo-HQ", "Alex-Port", "Giza-Tech", "Delta-Hub", "Upper-Egypt"], n),
        "category": np.random.choice(["Electronics", "Home", "Industrial", "Office", "Accessories"], n),
        "revenue": np.round(np.random.lognormal(mean=4.5, sigma=0.8, size=n), 2),
        "discount_pct": np.round(np.random.uniform(0, 0.25, n), 3),
        "satisfaction_score": np.random.choice([1, 2, 3, 4, 5, np.nan], n, p=[0.05, 0.08, 0.17, 0.35, 0.30, 0.05]),
    })
    out = RAW / "csv" / "Big_Data_55k_Test.csv"
    df.to_csv(out, index=False, encoding="utf-8-sig")
    print(f"[OK] Created: {out}")


# 5. Multi-Page PDF Table (Optional: requires reportlab)
def make_multipage_pdf():
    try:
        from reportlab.lib.pagesizes import A4
        from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph
        from reportlab.lib.styles import getSampleStyleSheet
        from reportlab.lib import colors
    except ImportError:
        print("[SKIP] reportlab not installed (skipping synthetic PDF generation).")
        return

    out = RAW / "pdf" / "Regional_Performance_Report.pdf"
    doc = SimpleDocTemplate(str(out), pagesize=A4)
    styles = getSampleStyleSheet()
    elements = [Paragraph("Table 1. Quarterly Regional Performance (2025-2026)", styles["Heading2"])]
    data = [["Region", "Quarter", "Revenue ($)", "Profit Margin", "Active Clients"]]
    for yr in ["2025", "2026"]:
        for q in ["Q1", "Q2", "Q3", "Q4"]:
            for reg in ["North", "South", "East", "West", "Central", "Coastal", "Delta", "Sinai"]:
                rev = f"${random.randint(50000, 450000):,}"
                margin = f"{random.uniform(8.5, 32.0):.1f}%"
                clients = str(random.randint(40, 600))
                data.append([reg, f"{q}-{yr}", rev, margin, clients])

    t = Table(data, repeatRows=1)
    t.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#14213D")),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.whitesmoke),
        ("GRID", (0, 0), (-1, -1), 0.5, colors.grey),
        ("FONTSIZE", (0, 0), (-1, -1), 9),
    ]))
    elements.append(t)
    doc.build(elements)
    print(f"[OK] Created: {out}")


if __name__ == "__main__":
    make_sales_excel()
    make_wide_budget()
    make_bom_csv()
    make_big_csv()
    make_multipage_pdf()
    print("\nAll stress-test files are ready inside Raw_Data/! Open App_GUI.py and test them.")
