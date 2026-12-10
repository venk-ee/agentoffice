"""Generate messy real-world .xlsx fixtures in ./workspace for manual agent testing."""

from datetime import date
from pathlib import Path

import openpyxl
from openpyxl.styles import Alignment, Font

DEFAULT_WORKSPACE = Path(__file__).resolve().parents[2] / "workspace"


def make_01_merged_multiheader_sales(output_dir: Path) -> Path:
    """Create a sales workbook with merged banner/2-row headers, blank row, and SUM formulas."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Regional Sales"

    ws["A1"] = "FY2025 Regional Sales Report (Draft - Do Not Distribute)"
    ws.merge_cells("A1:H1")
    ws["A1"].font = Font(bold=True, size=13)

    ws["A2"] = "Region"
    ws.merge_cells("A2:A3")
    ws["B2"] = "Q1 Actuals"
    ws.merge_cells("B2:D2")
    ws["E2"] = "Q2 Actuals"
    ws.merge_cells("E2:G2")
    ws["H2"] = "H1 Total"
    ws.merge_cells("H2:H3")

    for cell_ref in ("A2", "B2", "E2", "H2"):
        ws[cell_ref].font = Font(bold=True)
        ws[cell_ref].alignment = Alignment(horizontal="center", vertical="center")

    subheaders = ["Jan", "Feb", "Mar", "Apr", "May", "Jun"]
    for idx, label in enumerate(subheaders, start=2):
        cell = ws.cell(row=3, column=idx, value=label)
        cell.font = Font(bold=True)

    rows = [
        ("North", 12000, 13500, 14100, 15000, 14800, 16200),
        ("South", 9500, 10200, 9800, 11000, 11500, 12100),
        ("East", 18200, 17900, 19100, 20500, 21000, 22400),
        None,
        ("West - Retail", 7400, 7600, 8100, 8300, 8900, 9200),
        ("West - Online", 11200, 12400, 13900, 14500, 15800, 17100),
    ]

    for r_offset, row in enumerate(rows, start=4):
        if row is None:
            continue
        ws.cell(row=r_offset, column=1, value=row[0])
        for c_idx, val in enumerate(row[1:], start=2):
            ws.cell(row=r_offset, column=c_idx, value=val)
        ws.cell(row=r_offset, column=8, value=f"=SUM(B{r_offset}:G{r_offset})")

    ws["A10"] = "Total All Regions"
    ws["A10"].font = Font(bold=True)
    for col_idx, col_letter in enumerate("BCDEFGH", start=2):
        ws.cell(
            row=10,
            column=col_idx,
            value=f"=SUM({col_letter}4:{col_letter}6,{col_letter}8:{col_letter}9)",
        ).font = Font(bold=True)

    out = output_dir / "01_merged_multiheader_sales.xlsx"
    wb.save(out)
    return out


def make_02_messy_formats_and_gaps(output_dir: Path) -> Path:
    """Create a workbook starting at C5 with mixed dates, text currency, gaps, and sidecar stats."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Client Invoices"

    headers = ["Invoice ID", "Client", "Invoice Date", "Amount", "Status", "Notes"]
    for idx, header in enumerate(headers, start=3):
        ws.cell(row=5, column=idx, value=header).font = Font(bold=True)

    data = [
        ("INV-101", "Acme Corp", date(2025, 1, 15), 4500.00, "Paid", None),
        ("INV-102", "Beta LLC", "2025-02-03", "$3,200.50", "paid ", "Wire transfer"),
        ("INV-103", "Gamma Inc", "03/14/25", 1850, "OVERDUE", "Follow up"),
        ("INV-104", None, None, None, None, "Cancelled duplicate row"),
        ("INV-105", "Delta Co", date(2025, 4, 1), "TBD", "Pending", "Waiting PO"),
        ("INV-106", "Epsilon", date(2025, 4, 19), 7900.25, "Paid", None),
    ]
    for r_idx, row in enumerate(data, start=6):
        for c_idx, val in enumerate(row, start=3):
            cell = ws.cell(row=r_idx, column=c_idx, value=val)
            if isinstance(val, date):
                cell.number_format = "yyyy-mm-dd"

    ws["J5"] = "Quick Stats"
    ws["J5"].font = Font(bold=True)
    ws["J6"] = "Numeric Total"
    ws["K6"] = "=SUM(F6:F11)"
    ws["J7"] = "Paid Count"
    ws["K7"] = '=COUNTIF(G6:G11,"Paid")'

    out = output_dir / "02_messy_formats_and_gaps.xlsx"
    wb.save(out)
    return out


def make_03_cross_sheet_budget(output_dir: Path) -> Path:
    """Create a 4-sheet budget workbook with cross-sheet formulas and a legacy archive tab."""
    wb = openpyxl.Workbook()

    assump = wb.active
    assump.title = "Assumptions"
    assump["A1"] = "Parameter"
    assump["B1"] = "Value"
    assump["A2"] = "Tax Rate"
    assump["B2"] = 0.08
    assump["B2"].number_format = "0.0%"
    assump["A3"] = "Annual Growth"
    assump["B3"] = 0.12
    assump["B3"].number_format = "0.0%"
    assump["A4"] = "Budget Cap"
    assump["B4"] = 100000

    items = wb.create_sheet("LineItems")
    items.append(["Department", "Base Cost", "Projected Cost", "With Tax"])
    depts = [
        ("Engineering", 45000),
        ("Marketing", 22000),
        ("Operations", 18000),
        ("Support", 12000),
    ]
    for idx, (dept, cost) in enumerate(depts, start=2):
        items.cell(row=idx, column=1, value=dept)
        items.cell(row=idx, column=2, value=cost)
        items.cell(row=idx, column=3, value=f"=B{idx}*(1+Assumptions!$B$3)")
        items.cell(row=idx, column=4, value=f"=C{idx}*(1+Assumptions!$B$2)")

    summary = wb.create_sheet("Executive Summary")
    summary["A1"] = "Metric"
    summary["B1"] = "Amount"
    summary["A2"] = "Total Base Cost"
    summary["B2"] = "=SUM(LineItems!B2:B5)"
    summary["A3"] = "Total Projected (Pre-Tax)"
    summary["B3"] = "=SUM(LineItems!C2:C5)"
    summary["A4"] = "Total Projected (Post-Tax)"
    summary["B4"] = "=SUM(LineItems!D2:D5)"
    summary["A5"] = "Cap Status"
    summary["B5"] = '=IF(B4>Assumptions!B4,"Over Budget","Within Budget")'

    legacy = wb.create_sheet("Old_2024_Archive")
    legacy["A1"] = "Legacy archive - do not modify"
    legacy["A2"] = 99999

    out = output_dir / "03_cross_sheet_budget.xlsx"
    wb.save(out)
    return out


def make_04_wide_sparse_inventory(output_dir: Path) -> Path:
    """Create a 26-column sparse inventory sheet with duplicate Status/Total header names."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Warehouse"

    headers = [
        "SKU",
        "Name",
        "Category",
        "Status",
        "Total",
        None,
        None,
        None,
        "Warehouse_A",
        "Warehouse_B",
        "Warehouse_C",
        "Status",
        "Reorder_Level",
        "Unit_Cost",
        "Total",
        None,
        None,
        "Supplier",
        "Lead_Time_Days",
        "Notes",
        "Last_Audit",
        "Q1_Out",
        "Q2_Out",
        "Q3_Out",
        "Q4_Out",
        "Yearly_Out",
    ]
    for c_idx, header in enumerate(headers, start=1):
        if header:
            ws.cell(row=1, column=c_idx, value=header).font = Font(bold=True)

    skus = [
        (
            "SKU-001",
            "Widget A",
            "Hardware",
            "Active",
            50,
            20,
            10,
            "Active",
            30,
            12.5,
            "Acme",
            7,
            10,
            15,
            12,
            18,
        ),
        (
            "SKU-002",
            "Cable B",
            "Accessories",
            "Low",
            5,
            0,
            2,
            "Active",
            15,
            4.0,
            "BoltCo",
            3,
            40,
            35,
            50,
            45,
        ),
        (
            "SKU-003",
            "Sensor C",
            "Electronics",
            "Active",
            100,
            45,
            30,
            "Active",
            25,
            29.99,
            "SenseInc",
            14,
            5,
            8,
            6,
            9,
        ),
    ]
    for r_idx, row in enumerate(skus, start=2):
        ws.cell(row=r_idx, column=1, value=row[0])
        ws.cell(row=r_idx, column=2, value=row[1])
        ws.cell(row=r_idx, column=3, value=row[2])
        ws.cell(row=r_idx, column=4, value=row[3])
        ws.cell(row=r_idx, column=5, value=f"=SUM(I{r_idx}:K{r_idx})")
        ws.cell(row=r_idx, column=9, value=row[4])
        ws.cell(row=r_idx, column=10, value=row[5])
        ws.cell(row=r_idx, column=11, value=row[6])
        ws.cell(row=r_idx, column=12, value=row[7])
        ws.cell(row=r_idx, column=13, value=row[8])
        ws.cell(row=r_idx, column=14, value=row[9])
        ws.cell(row=r_idx, column=15, value=f"=E{r_idx}*N{r_idx}")
        ws.cell(row=r_idx, column=18, value=row[10])
        ws.cell(row=r_idx, column=19, value=row[11])
        ws.cell(row=r_idx, column=22, value=row[12])
        ws.cell(row=r_idx, column=23, value=row[13])
        ws.cell(row=r_idx, column=24, value=row[14])
        ws.cell(row=r_idx, column=25, value=row[15])
        ws.cell(row=r_idx, column=26, value=f"=SUM(V{r_idx}:Y{r_idx})")

    out = output_dir / "04_wide_sparse_inventory.xlsx"
    wb.save(out)
    return out


def make_05_broken_formulas_audit(output_dir: Path) -> Path:
    """Create a workbook with #DIV/0!, #VALUE!, broken sheet refs, and hardcoded values."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Margin Audit"

    ws.append(["Product", "Units", "Unit Price", "Revenue", "Cost", "Gross Margin %"])
    rows = [
        ("Alpha", 100, 25, "=B2*C2", 1500, "=(D2-E2)/D2"),
        ("Beta", 0, 40, "=B3*C3", 800, "=(D3-E3)/D3"),
        ("Gamma", 50, 30, 1500, 900, "=(D4-E4)/D4"),
        ("Delta", 80, "N/A", "=B5*C5", 1000, "=(D5-E5)/D5"),
        ("Epsilon", 60, 20, "=B6*C6", 700, "=D6/Sheet99!A1"),
    ]
    for row in rows:
        ws.append(list(row))

    ws["A8"] = "Total Revenue"
    ws["D8"] = "=SUM(D2:D6)"

    out = output_dir / "05_broken_formulas_audit.xlsx"
    wb.save(out)
    return out


def make_06_large_transactions_ledger(output_dir: Path) -> Path:
    """Create a 250-row ledger with inconsistent category casing, refunds, and a SUM footer."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Transactions"

    ws.append(["Txn_ID", "Date", "Category", "Vendor", "Amount"])
    categories = [
        "Travel",
        "travel",
        "TRAVEL ",
        "Software",
        "software ",
        "Meals",
        "Office Supplies",
    ]
    vendors = ["Uber", "AWS", "GitHub", "Delta", "Sweetgreen", "Staples"]

    for i in range(1, 251):
        cat = categories[i % len(categories)]
        vendor = vendors[i % len(vendors)]
        amount = round(((i * 37) % 450) + 12.5, 2)
        if i % 19 == 0:
            amount = -amount
        ws.append(
            [
                f"TXN-{i:04d}",
                date(2025, ((i - 1) % 12) + 1, ((i - 1) % 28) + 1),
                cat,
                vendor,
                amount,
            ]
        )

    ws.cell(row=252, column=1, value="NET TOTAL").font = Font(bold=True)
    ws.cell(row=252, column=5, value="=SUM(E2:E251)").font = Font(bold=True)

    out = output_dir / "06_large_transactions_ledger.xlsx"
    wb.save(out)
    return out


def generate_all(output_dir: Path = DEFAULT_WORKSPACE) -> list[Path]:
    """Generate all messy .xlsx fixtures in output_dir and return their paths."""
    output_dir.mkdir(parents=True, exist_ok=True)
    return [
        make_01_merged_multiheader_sales(output_dir),
        make_02_messy_formats_and_gaps(output_dir),
        make_03_cross_sheet_budget(output_dir),
        make_04_wide_sparse_inventory(output_dir),
        make_05_broken_formulas_audit(output_dir),
        make_06_large_transactions_ledger(output_dir),
    ]


if __name__ == "__main__":
    paths = generate_all()
    print(f"Generated {len(paths)} messy workbooks in {DEFAULT_WORKSPACE}")
