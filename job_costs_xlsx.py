"""Job cost cards as an Excel workbook.

  python job_costs_xlsx.py [output.xlsx] [--start YYYY-MM-DD] [--end YYYY-MM-DD] [--jobs-only]

Sheets: Summary (one row per customer/job, linked to its card), Cost cards (a printable card per job:
totals, cost by account, every line), All lines (flat table for filters and pivot tables).
Also used by the app's "Download Excel" button on the Job cost cards report.
"""
import argparse
import io
from collections import defaultdict
from datetime import date

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.hyperlink import Hyperlink
from openpyxl.worksheet.pagebreak import Break


def _link(cell, target):
    cell.hyperlink = Hyperlink(ref=cell.coordinate, location=target)
    cell.font = Font(color="0563C1", underline="single")

import db

SECTIONS = (("Income", db.INCOME_TYPES, -1), ("Cost of sales", db.COGS_TYPES, 1), ("Other costs", db.EXPENSE_TYPES, 1))
MONEY = '#,##0.00;[Red]-#,##0.00'
NAVY = "14213D"
HEAD = Font(bold=True, color="FFFFFF")
HEAD_FILL = PatternFill("solid", fgColor=NAVY)
SUB_FILL = PatternFill("solid", fgColor="EEF1F6")
TITLE_FILL = PatternFill("solid", fgColor="E9A23B")
BOLD = Font(bold=True)
TOP = Border(top=Side(style="thin", color="333333"))


def display(name):
    for junk in ("-®", "-�", "®", "�"):
        name = name.replace(junk, "")
    return name.strip()


def collect(con, start=None, end=None, jobs_only=False):
    """Return {raw name: {"lines": [...], totals}} for every customer/job with P&L lines."""
    pl = db.INCOME_TYPES + db.COGS_TYPES + db.EXPENSE_TYPES
    where, params = "", list(pl)
    if start:
        where += " AND t.date>=?"; params.append(str(start))
    if end:
        where += " AND t.date<=?"; params.append(str(end))
    rows = con.execute(
        f"""SELECT s.name, t.date, t.type ttype, t.num, s.memo, a.full_name account, a.type,
                   s.debit-s.credit v
            FROM splits s JOIN accounts a ON a.id=s.account_id JOIN transactions t ON t.id=s.trans_id
            WHERE s.name<>'' AND a.type IN ({",".join("?" * len(pl))}){where}
            ORDER BY s.name, t.date, t.id, s.id""", params).fetchall()
    vendors = {r[0] for r in con.execute("SELECT full_name FROM vendors")}
    customers = {r[0] for r in con.execute("SELECT full_name FROM customers")}
    jobs = {}
    for r in rows:
        name = r["name"]
        if ":" not in name and (jobs_only or (name in vendors and name not in customers)):
            continue
        sec = next(i for i, (_, types, _) in enumerate(SECTIONS) if r["type"] in types)
        jobs.setdefault(name, []).append((sec, r["date"], r["ttype"], r["num"], r["account"], r["memo"] or "",
                                          r["v"] * SECTIONS[sec][2]))
    out = {}
    for name, lines in jobs.items():
        t = [sum(l[6] for l in lines if l[0] == i) for i in range(3)]
        if all(abs(x) < 0.005 for x in t):
            continue
        cost = t[1] + t[2]
        out[name] = {"lines": lines, "income": t[0], "cogs": t[1], "other": t[2], "cost": cost,
                     "profit": t[0] - cost, "margin": (t[0] - cost) / t[0] if abs(t[0]) > 0.005 else None,
                     "first": min(l[1] for l in lines), "last": max(l[1] for l in lines)}
    return out


def _header(ws, row, labels, widths=None):
    for i, h in enumerate(labels, 1):
        c = ws.cell(row, i, h)
        c.font, c.fill = HEAD, HEAD_FILL
        c.alignment = Alignment(vertical="center", wrap_text=True)
    if widths:
        for i, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(i)].width = w


def _d(iso):
    return date.fromisoformat(iso) if iso else None


def build(con, company="", currency="", start=None, end=None, jobs_only=False):
    jobs = collect(con, start, end, jobs_only)
    order = sorted(jobs, key=lambda n: -jobs[n]["cost"])
    period = f"{start or 'start'} to {end or 'latest'}" if (start or end) else "all dates"
    wb = Workbook()

    # ---- Cost cards (built first so Summary can link to each card's row)
    cards = wb.active
    cards.title = "Cost cards"
    widths = [12, 16, 14, 42, 48, 18]
    for i, w in enumerate(widths, 1):
        cards.column_dimensions[get_column_letter(i)].width = w
    anchor = {}
    r = 1
    for name in order:
        j = jobs[name]
        anchor[name] = r
        cust, _, job = display(name).partition(":")
        c = cards.cell(r, 1, f"COST CARD  ·  {display(name)}")
        c.font = Font(bold=True, size=13, color=NAVY)
        for col in range(1, 7):
            cards.cell(r, col).fill = TITLE_FILL
        r += 1
        cards.cell(r, 1, f"{company} · {currency} · {period} · customer: {cust}" + (f" · job: {job}" if job else "")
                   + f" · activity {j['first']} to {j['last']}").font = Font(italic=True, color="666666")
        r += 2
        for label, key in (("Income", "income"), ("Cost of sales", "cogs"), ("Other costs", "other"),
                           ("Total cost", "cost"), ("Profit", "profit")):
            cards.cell(r, 4, label).font = BOLD if key in ("cost", "profit") else Font()
            v = cards.cell(r, 6, round(j[key], 2)); v.number_format = MONEY
            if key in ("cost", "profit"):
                v.font = BOLD
            r += 1
        cards.cell(r, 4, "Margin")
        m = cards.cell(r, 6, j["margin"] if j["margin"] is not None else "—")
        m.number_format = "0.0%"
        r += 2
        # cost by account
        _header(cards, r, ["", "", "Section", "Account", "Lines", "Amount"]); r += 1
        for i, (title, _, _) in enumerate(SECTIONS):
            acc = defaultdict(lambda: [0.0, 0])
            for l in j["lines"]:
                if l[0] == i:
                    acc[l[4]][0] += l[6]; acc[l[4]][1] += 1
            for a, (v, n) in sorted(acc.items(), key=lambda x: -abs(x[1][0])):
                cards.cell(r, 3, title); cards.cell(r, 4, a); cards.cell(r, 5, n)
                cards.cell(r, 6, round(v, 2)).number_format = MONEY
                r += 1
        r += 1
        # every line
        _header(cards, r, ["Date", "Type", "Num", "Account", "Memo", "Amount"]); r += 1
        for i, (title, _, _) in enumerate(SECTIONS):
            sec = [l for l in j["lines"] if l[0] == i]
            if not sec:
                continue
            for col in range(1, 7):
                cards.cell(r, col).fill = SUB_FILL
            cards.cell(r, 1, title).font = BOLD; r += 1
            for _, d, tt, num, a, memo, v in sec:
                cards.cell(r, 1, _d(d)).number_format = "dd/mm/yyyy"
                cards.cell(r, 2, tt); cards.cell(r, 3, num); cards.cell(r, 4, a); cards.cell(r, 5, memo)
                cards.cell(r, 6, round(v, 2)).number_format = MONEY
                r += 1
            cards.cell(r, 5, f"Total {title.lower()}").font = BOLD
            t = cards.cell(r, 6, round(sum(l[6] for l in sec), 2)); t.number_format = MONEY; t.font = BOLD
            for col in (5, 6):
                cards.cell(r, col).border = TOP
            r += 1
        _link(cards.cell(r, 1, "Back to Summary"), "'Summary'!A1")
        r += 3
        cards.row_breaks.append(Break(id=r - 2))
    cards.page_setup.orientation = "landscape"
    cards.page_setup.fitToWidth = 1
    cards.page_setup.fitToHeight = 0
    cards.sheet_properties.pageSetUpPr.fitToPage = True

    # ---- Summary
    ws = wb.create_sheet("Summary", 0)
    ws["A1"] = f"Job cost cards · {company}"
    ws["A1"].font = Font(bold=True, size=14, color=NAVY)
    ws["A2"] = (f"{currency} · {period} · {len(order)} customers/jobs · built from every income and cost line tagged "
                "with the customer or job in QuickBooks. Click a name to open its cost card.")
    ws["A2"].font = Font(italic=True, color="666666")
    cols = ["Customer:Job", "Customer", "Job", "Kind", "Income", "Cost of sales", "Other costs", "Total cost",
            "Profit", "Margin", "First date", "Last date", "Lines"]
    _header(ws, 4, cols, [46, 34, 30, 10, 16, 16, 16, 16, 16, 9, 12, 12, 8])
    r = 5
    for name in order:
        j = jobs[name]
        cust, _, job = display(name).partition(":")
        c = ws.cell(r, 1, display(name))
        _link(c, f"'Cost cards'!A{anchor[name]}")
        ws.cell(r, 2, cust); ws.cell(r, 3, job); ws.cell(r, 4, "Job" if job else "Customer")
        for k, key in enumerate(("income", "cogs", "other", "cost", "profit"), 5):
            ws.cell(r, k, round(j[key], 2)).number_format = MONEY
        m = ws.cell(r, 10, j["margin"]); m.number_format = "0.0%"
        ws.cell(r, 11, _d(j["first"])).number_format = "dd/mm/yyyy"
        ws.cell(r, 12, _d(j["last"])).number_format = "dd/mm/yyyy"
        ws.cell(r, 13, len(j["lines"]))
        r += 1
    last = r - 1
    ws.cell(r, 1, "TOTAL").font = BOLD
    for k in range(5, 10):
        L = get_column_letter(k)
        c = ws.cell(r, k, f"=SUBTOTAL(9,{L}5:{L}{last})")
        c.number_format, c.font, c.border = MONEY, BOLD, TOP
    ws.auto_filter.ref = f"A4:M{last}"
    ws.freeze_panes = "B5"

    # ---- All lines
    al = wb.create_sheet("All lines")
    _header(al, 1, ["Customer:Job", "Customer", "Job", "Section", "Date", "Type", "Num", "Account", "Memo", "Amount"],
            [46, 34, 30, 14, 12, 16, 14, 42, 48, 16])
    r = 2
    for name in order:
        cust, _, job = display(name).partition(":")
        for sec, d, tt, num, a, memo, v in jobs[name]["lines"]:
            al.append([display(name), cust, job, SECTIONS[sec][0], _d(d), tt, num, a, memo, round(v, 2)])
            al.cell(r, 5).number_format = "dd/mm/yyyy"
            al.cell(r, 10).number_format = MONEY
            r += 1
    al.auto_filter.ref = f"A1:J{max(r - 1, 1)}"
    al.freeze_panes = "A2"
    return wb, jobs


def to_bytes(wb):
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


if __name__ == "__main__":
    import os
    import app as webapp  # loads .env settings (company, currency)

    ap = argparse.ArgumentParser()
    ap.add_argument("out", nargs="?", default="job-cost-cards.xlsx")
    ap.add_argument("--start"); ap.add_argument("--end")
    ap.add_argument("--jobs-only", action="store_true", help="only Customer:Job names, not plain customers")
    a = ap.parse_args()
    con = db.connect()
    wb, jobs = build(con, webapp.COMPANY, webapp.CURRENCY, a.start, a.end, a.jobs_only)
    wb.save(a.out)
    tot = {k: sum(j[k] for j in jobs.values()) for k in ("income", "cogs", "other", "profit")}
    print(f"{len(jobs)} cost cards -> {os.path.abspath(a.out)}")
    print("  income {income:,.2f}  cost of sales {cogs:,.2f}  other costs {other:,.2f}  profit {profit:,.2f}".format(**tot))
