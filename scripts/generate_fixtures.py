"""Deterministic synthetic fixture generator for excel-automator.

All data is 100% fictional (example.com emails and dummy digits).
Run: .venv\\Scripts\\python.exe scripts\\generate_fixtures.py
"""

from __future__ import annotations

import csv
import random
from pathlib import Path

from openpyxl import Workbook

SEED = 42
ROOT = Path(__file__).resolve().parents[1]
FIXTURES_DIR = ROOT / "tests" / "fixtures"

GENERIC_HEADERS = [
    "id",
    "full_name",
    "email",
    "phone",
    "invoice_date",
    "due_date",
    "amount_due",
    "amount_paid",
    "status",
    "notes",
]

MESSY_HEADERS = [*GENERIC_HEADERS, "unused_blank_col"]


def _messy_client_rows() -> list[list[object]]:
    blank = [None] * len(MESSY_HEADERS)
    row_jane_doe = [
        1,
        "  jane DOE  ",
        " JANE.DOE@Example.com ",
        "0712345678",
        "2026-12-01",
        "2026-12-31",
        "KES 4,500.00",
        "KES 1,500.00",
        "Paid",
        "  Leading/trailing spaces  ",
        None,
    ]
    row_mary_otieno = [
        3,
        "mary otieno",
        "mary.otieno@example.com",
        "+254 712 345 678",
        "Dec 5, 2026",
        "Jan 4, 2027",
        3000,
        None,
        "Overdue",
        "Mixed date format",
        None,
    ]
    return [
        # 1: leading/trailing/repeated spaces, mixed case, currency string
        row_jane_doe,
        # 2: NBSP, mixed date format, "1,200" string vs numeric, phone 254...
        [
            2,
            "PETER KAMAU\u00a0",
            "peter.kamau@example.com",
            "254712345678",
            "01/12/2026",
            "31/12/2026",
            "1,200",
            1200,
            "Pending",
            "NBSP at end; zero-width\u200b char",
            None,
        ],
        # 3: lowercase name, +254 spaced phone, "Dec 5, 2026", numeric 3000, blank paid
        row_mary_otieno,
        # 4: fuzzy pair A (John Mwangi), unparseable due date "TBD"
        [
            4,
            "John Mwangi",
            "john.mwangi@example.com",
            "0110 223 344",
            "2026-11-15",
            "TBD",
            "KES 2,750.50",
            "KES 2,750.50",
            "Paid",
            "Fuzzy pair: John Mwangi",
            None,
        ],
        # 5: fuzzy pair B (Jon Mwangi)
        [
            5,
            "Jon Mwangi",
            "jon.mwangi@example.com",
            "0712345678",
            "2026-11-20",
            "2026-12-20",
            "KES 2,750.50",
            "",
            "Pending",
            "Fuzzy duplicate of John Mwangi",
            None,
        ],
        # 6: fuzzy pair A (Amina Hassan)
        [
            6,
            "Amina Hassan",
            "amina.hassan@example.com",
            "0722000111",
            "2026-10-01",
            "2026-10-31",
            "KES 8,000.00",
            "KES 4,000.00",
            "Overdue",
            "Fuzzy pair: Amina Hassan",
            None,
        ],
        # 7: fuzzy pair B (Amina Hasan)
        [
            7,
            "Amina Hasan",
            "amina.hasan@example.com",
            "0722000112",
            "2026-10-14",
            "2026-11-14",
            "KES 7,500.00",
            "",
            "Pending",
            "Fuzzy duplicate of Amina Hassan",
            None,
        ],
        # 8: repeated internal spaces + NBSP
        [
            8,
            "  Brian   Ochieng\u00a0",
            "brian.ochieng@example.com",
            "0733555666",
            "2026-09-09",
            "2026-10-09",
            "KES 3,100.00",
            "KES 3,100.00",
            "Closed",
            "Repeated internal spaces + nbsp",
            None,
        ],
        # 9: DD/MM/YYYY dates, "1,200" strings
        [
            9,
            "Lucy Wanjiru",
            "lucy.wanjiru@example.com",
            "0110 223 344",
            "01/02/2027",
            "01/03/2027",
            "1,200",
            "1,200",
            "Paid",
            "DD/MM/YYYY dates",
            None,
        ],
        # 10: uppercase name, numeric amount_due 3000
        [
            10,
            "DAVID KIPRONO",
            "david.kiprono@example.com",
            "254711111111",
            "2026-12-01",
            "2026-12-31",
            3000,
            "KES 1,000.00",
            "Pending",
            "Uppercase name; numeric amount_due",
            None,
        ],
        # 11: completely blank row #1
        blank,
        # 12: exact duplicate of row 1
        list(row_jane_doe),
        # 13: zero-width space in name, invalid phone, blank amount_due
        [
            11,
            "Peter\u200b Kamau",
            "peter.kamau2@example.com",
            "12345",
            "2026-08-31",
            "2026-09-30",
            None,
            "KES 0.00",
            "Overdue",
            "Invalid phone; blank amount_due",
            None,
        ],
        # 14: readable dates "Dec 12, 2026"
        [
            12,
            "Grace Akinyi",
            "grace.akinyi@example.com",
            "+254 722 000 111",
            "Dec 12, 2026",
            "Dec 31, 2026",
            "KES 6,400.00",
            "KES 6,400.00",
            "Paid",
            None,
            None,
        ],
        # 15: exact duplicate of row 3
        list(row_mary_otieno),
        # 16: pending with large amount and blank paid
        [
            13,
            "Samuel Njoroge",
            "samuel.njoroge@example.com",
            "0790000111",
            "2026-07-04",
            "2026-08-04",
            "KES 12,000.00",
            None,
            "Pending",
            "Large amount",
            None,
        ],
        # 17: completely blank row #2
        blank,
        # 18: closed
        [
            14,
            "Faith Wambua",
            "faith.wambua@example.com",
            "0110 223 344",
            "15/06/2026",
            "15/07/2026",
            "KES 900.00",
            "KES 900.00",
            "Closed",
            None,
            None,
        ],
        # 19: name differs from row 1 only by whitespace/invisible chars
        [
            15,
            "  \u00a0jane DOE  \u200b",
            "jane.doe2@example.com",
            "0712345678",
            "2026-12-01",
            "2026-12-31",
            "KES 4,500.00",
            "KES 1,500.00",
            "Paid",
            "Name differs from row 1 by invisible chars",
            None,
        ],
        # 20: uppercase name, overdue
        [
            16,
            "KEVIN OTIENO",
            "kevin.otieno@example.com",
            "254712999888",
            "2026-12-05",
            "2027-01-05",
            "KES 5,250.00",
            None,
            "Overdue",
            None,
            None,
        ],
        # 21: closed
        [
            17,
            "Rebecca Chebet",
            "rebecca.chebet@example.com",
            "0722333444",
            "2026-10-22",
            "2026-11-22",
            "KES 4,000.00",
            "KES 4,000.00",
            "Closed",
            None,
            None,
        ],
        # 22: overdue with partial payment
        [
            18,
            "Daniel Mutua",
            "daniel.mutua@example.com",
            "254701234567",
            "2026-09-18",
            "2026-10-18",
            "KES 1,500.00",
            "KES 500.00",
            "Overdue",
            None,
            None,
        ],
        # 23: paid
        [
            19,
            "Esther Wanjiku",
            "esther.wanjiku@example.com",
            "+254 733 555 777",
            "2026-11-30",
            "2026-12-30",
            "KES 2,200.00",
            "KES 2,200.00",
            "Paid",
            None,
            None,
        ],
        # 24: pending
        [
            20,
            "Moses Kariuki",
            "moses.kariuki@example.com",
            "0711000222",
            "2026-12-02",
            "2027-01-02",
            "KES 7,800.00",
            None,
            "Pending",
            "Last numbered row",
            None,
        ],
        # 25: closed
        [
            21,
            "Cynthia Adhiambo",
            "cynthia.adhiambo@example.com",
            "0110 223 344",
            "2026-06-11",
            "2026-07-11",
            "KES 3,600.00",
            "KES 3,600.00",
            "Closed",
            None,
            None,
        ],
    ]


def _write_messy_clients_xlsx() -> tuple[str, int, str]:
    wb = Workbook()
    ws = wb.active
    ws.title = "Clients"
    ws.append(MESSY_HEADERS)
    rows = _messy_client_rows()
    for row in rows:
        ws.append(row)
    path = FIXTURES_DIR / "messy_clients.xlsx"
    wb.save(path)
    return "messy_clients.xlsx", len(rows), "rows"


def _write_messy_clients_csv() -> tuple[str, int, str]:
    rows = [
        [1, "René Dupont", "rene.dupont@example.com", "0712000001", "2026-12-01", "2026-12-31", "€1,250.00", "€1,250.00", "Paid", "Accented name + euro sign"],
        [2, "Zoë Müller", "zoe.muller@example.com", "0722000002", "2026-12-02", "2027-01-02", "£300", "£300", "Paid", "Smart quote ’ and pound sign"],
        [3, "François Ochieng", "francois.ochieng@example.com", "0733000003", "2026-12-03", "2027-01-03", "€2,400.00", "", "Pending", "Cedilla name"],
        [4, "José Njoroge", "jose.njoroge@example.com", "0744000004", "2026-11-04", "2026-12-04", "£1,100", "£1,100", "Paid", "Accented e acute"],
        [5, "Chloé Wambua", "chloe.wambua@example.com", "0755000005", "2026-11-05", "2026-12-05", "€980.50", "€400.00", "Overdue", "Smart “quoted” note"],
        [6, "Björn Kariuki", "bjorn.kariuki@example.com", "0766000006", "2026-10-06", "2026-11-06", "€3,000.00", "€3,000.00", "Closed", "Umlaut name"],
        [7, "Åsa Otieno", "asa.otieno@example.com", "0777000007", "2026-10-07", "2026-11-07", "£450", "", "Pending", "Ring accent name"],
        [8, "Noël Mutua", "noel.mutua@example.com", "0788000008", "2026-09-08", "2026-10-08", "€1,750.00", "€1,750.00", "Paid", "Diaeresis name"],
        [9, "Céline Chebet", "celine.chebet@example.com", "0799000009", "2026-09-09", "2026-10-09", "€620.00", "€300.00", "Overdue", "É accent; tester’s note"],
        [10, "André Kamau", "andre.kamau@example.com", "0700000010", "2026-08-10", "2026-09-10", "£2,100.00", "£2,100.00", "Closed", "Euro sign € and pound sign £"],
    ]
    path = FIXTURES_DIR / "messy_clients.csv"
    with path.open("w", encoding="cp1252", newline="") as fh:
        writer = csv.writer(fh)
        writer.writerow(GENERIC_HEADERS)
        writer.writerows(rows)
    return "messy_clients.csv", len(rows), "rows"


def _write_formula_protected_xlsx() -> tuple[str, int, str]:
    wb = Workbook()
    ws = wb.active
    ws.title = "Invoices"
    ws.append(["Item", "Quantity", "Unit Price", "Line Total"])
    ws.append(["Widget A", 2, 1500, "=B2*C2"])
    ws.append(["Widget B", 3, 800, "=B3*C3"])
    ws.append(["Widget C", 1, 2500, "=B4*C4"])
    ws.append(["Widget D", 4, 500, "=B5*C5"])
    ws.append(["Total", None, None, "=SUM(D2:D5)"])
    ws.append(["Item count", None, None, "=COUNTA(A2:A5)"])
    path = FIXTURES_DIR / "formula_protected.xlsx"
    wb.save(path)
    return "formula_protected.xlsx", 6, "rows"


def _reconcile_rows() -> tuple[list[list[object]], list[list[object]]]:
    base = [
        [1, "Alice Kimani", "alice.kimani@example.com", "0712000101", "2026-12-01", "2026-12-31", 4500, 4500, "Paid", "Exact match"],
        [2, "Ben Otieno", "ben.otieno@example.com", "0712000102", "2026-12-02", "2027-01-02", 1200, 0, "Pending", "Exact match"],
        [3, "Clara Wanjiku", "clara.wanjiku@example.com", "0712000103", "2026-11-03", "2026-12-03", 3000, 0, "Overdue", "Exact match"],
        [4, "David Mwangi", "david.mwangi@example.com", "0712000104", "2026-11-04", "2026-12-04", 8000, 8000, "Paid", "Exact match"],
        [5, "Eva Achieng", "eva.achieng@example.com", "0712000105", "2026-10-05", "2026-11-05", 2500, 2500, "Closed", "Exact match"],
        [6, "Felix Mutua", "felix.mutua@example.com", "0712000106", "2026-10-06", "2026-11-06", 5600, 2000, "Pending", "Exact match"],
    ]
    row7_a = [7, "Grace Njeri", "grace.njeri@example.com", "0712000107", "2026-09-07", "2026-10-07", 3000, 0, "Pending", "Value mismatch: amount_due"]
    row7_b = [7, "Grace Njeri", "grace.njeri@example.com", "0712000107", "2026-09-07", "2026-10-07", 3500, 0, "Pending", "Value mismatch: amount_due"]
    row8_a = [8, "Henry Kiprop", "henry.kiprop@example.com", "0712000108", "2026-09-08", "2026-10-08", 4200, 4200, "Paid", "Value mismatch: status"]
    row8_b = [8, "Henry Kiprop", "henry.kiprop@example.com", "0712000108", "2026-09-08", "2026-10-08", 4200, 4200, "Overdue", "Value mismatch: status"]
    only_a = [
        [9, "Irene Chebet", "irene.chebet@example.com", "0712000109", "2026-08-09", "2026-09-09", 1500, 0, "Pending", "Only in A"],
        [10, "James Ouma", "james.ouma@example.com", "0712000110", "2026-08-10", "2026-09-10", 900, 0, "Overdue", "Only in A"],
    ]
    only_b = [
        [11, "Karen Wambui", "karen.wambui@example.com", "0712000111", "2026-07-11", "2026-08-11", 6100, 6100, "Paid", "Only in B"],
        [12, "Leo Njoroge", "leo.njoroge@example.com", "0712000112", "2026-07-12", "2026-08-12", 2300, 0, "Pending", "Only in B"],
    ]
    rows_a = [*base, row7_a, row8_a, *only_a]
    rows_b = [*base, row7_b, row8_b, *only_b]
    return rows_a, rows_b


def _write_reconcile_workbooks() -> list[tuple[str, int, str]]:
    rows_a, rows_b = _reconcile_rows()
    summaries: list[tuple[str, int, str]] = []
    for name, rows in (("reconcile_a.xlsx", rows_a), ("reconcile_b.xlsx", rows_b)):
        wb = Workbook()
        ws = wb.active
        ws.title = "Ledger"
        ws.append(GENERIC_HEADERS)
        for row in rows:
            ws.append(row)
        path = FIXTURES_DIR / name
        wb.save(path)
        summaries.append((name, len(rows), "rows"))
    return summaries


def _write_monthly_tabs_xlsx(rng: random.Random) -> tuple[str, int, str]:
    wb = Workbook()
    tab_specs = [
        (
            "Jan",
            ["Client Name", "Email Address", "Phone Number", "Amount", "Status"],
            ["Ava Kilonzo", "Bram Oduya", "Cara Nyambura", "Duke Onyango", "Elin Auma"],
        ),
        (
            "Feb",
            ["full name", "email", "Tel", "Total Due", "status"],
            ["Femi Omondi", "Gina Chepkoech", "Hugo Maina", "Iris Nafula", "Jude Barasa"],
        ),
        (
            "Mar",
            ["CLIENT NAME", "Email address", "Phone number", "AMOUNT", "Status"],
            ["Kara Atieno", "Liam Mureithi", "Mina Wafula", "Nico Kiptoo", "Opal Wanjala"],
        ),
    ]
    total_rows = 0
    first = True
    for tab_index, (tab_name, headers, names) in enumerate(tab_specs, start=1):
        ws = wb.active if first else wb.create_sheet()
        first = False
        ws.title = tab_name
        ws.append(headers)
        for idx, full_name in enumerate(names, start=1):
            email = f"{full_name.lower().replace(' ', '.')}@example.com"
            phone = f"07{tab_index}{idx:02d}00000"
            amount = rng.randint(1500, 9000)
            status = ["Paid", "Pending", "Overdue", "Closed", "Pending"][idx - 1]
            ws.append([full_name, email, phone, amount, status])
            total_rows += 1
    path = FIXTURES_DIR / "monthly_tabs.xlsx"
    wb.save(path)
    return "monthly_tabs.xlsx", total_rows, "rows (3 tabs)"


def main() -> int:
    rng = random.Random(SEED)
    FIXTURES_DIR.mkdir(parents=True, exist_ok=True)

    entries: list[tuple[str, int, str]] = []
    entries.append(_write_messy_clients_xlsx())
    entries.append(_write_messy_clients_csv())
    entries.append(_write_formula_protected_xlsx())
    entries.extend(_write_reconcile_workbooks())
    entries.append(_write_monthly_tabs_xlsx(rng))

    print(f"Synthetic fixtures written to {FIXTURES_DIR}")
    print("-" * 56)
    for name, rows, row_label in entries:
        size = (FIXTURES_DIR / name).stat().st_size
        print(f"{name:<24} {size:>8} bytes  {rows:>3} {row_label}")
    print("-" * 56)
    print(f"Generated {len(entries)} of 6 fixture files (seed={SEED}).")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
