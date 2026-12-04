"""Job cost cards as an Excel workbook.

  python job_costs_xlsx.py [output.xlsx] [--by jobno|customer] [--job JOB/YY/NNNN] [--start YYYY-MM-DD]
                           [--end YYYY-MM-DD] [--jobs-only]

--by jobno (default): one card per job number (e.g. JOB/24/0001). A line belongs to a job when its memo carries
  the job number (invoices made from an estimate carry "Estimate JOB/..:", stock issued to a job carries the
  number), when the invoice's Reference field holds it, or (cost lines) when its Customer:Job name is used by
  exactly one job number.
--by customer: one card per customer or Customer:Job name (lines tagged with that name).

With the item-level export loaded (python import_item_lines.py), every sales line shows its item code, quantity
and rate, stock issued to a job is broken down item by item, and each job card lists its quotation (the
estimate numbered with the job number) line by line. Without it, item codes are matched from line descriptions.

Sheets: Summary (one row per job, linked to its card), Cost cards (printable card per job: totals, cost by
account, every line, the quotation), All lines and Quotation lines (flat tables for filters and pivot tables).
Also used by the app's "Download Excel" buttons on the Job cost cards report.
"""
import argparse
import io
import re
from collections import Counter, defaultdict
from datetime import date

from openpyxl import Workbook
from openpyxl.cell import WriteOnlyCell
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.hyperlink import Hyperlink
from openpyxl.worksheet.pagebreak import Break

import db

SECTIONS = (("Income", db.INCOME_TYPES, -1), ("Cost of sales", db.COGS_TYPES, 1), ("Other costs", db.EXPENSE_TYPES, 1))
PL_TYPES = db.INCOME_TYPES + db.COGS_TYPES + db.EXPENSE_TYPES
JOB_NO = re.compile(r"\bJOB\s*/\s*(\d{2,4})\s*/\s*(\d{3,6})\b", re.I)
EST_MEMO = re.compile(r"Estimate\s+JOB\s*/\s*\d{2,4}\s*/\s*\d{3,6}\s*:\s*(.*)", re.I)
MONEY = '#,##0.00;[Red]-#,##0.00'
QTY = '#,##0.##;[Red]-#,##0.##'
NAVY = "14213D"
HEAD = Font(bold=True, color="FFFFFF")
HEAD_FILL = PatternFill("solid", fgColor=NAVY)
SUB_FILL = PatternFill("solid", fgColor="EEF1F6")
QUOTE_FILL = PatternFill("solid", fgColor="E7F3EA")
TITLE_FILL = PatternFill("solid", fgColor="E9A23B")
BOLD = Font(bold=True)
TOP = Border(top=Side(style="thin", color="333333"))
CHUNK = 900


def display(name):
    for junk in ("-®", "-�", "®", "�"):
        name = (name or "").replace(junk, "")
    return name.strip()


def job_numbers(text):
    return [f"JOB/{a}/{b}" for a, b in JOB_NO.findall(text or "")]


def _section(acc_type):
    return next(i for i, (_, types, _) in enumerate(SECTIONS) if acc_type in types)


def _norm(text):
    return re.sub(r"\s+", " ", text or "").strip().lower()


def _chunks(seq, n=CHUNK):
    seq = list(seq)
    for i in range(0, len(seq), n):
        yield seq[i:i + n]


def has_item_lines(con):
    try:
        return con.execute("SELECT 1 FROM item_lines LIMIT 1").fetchone() is not None
    except Exception:
        return False


class ItemIndex:
    """Fallback when the item-level export is not loaded: a line whose memo equals exactly one item code's
    description gets that code (same code as a Service and an Inventory Part counts as one)."""

    def __init__(self, con):
        self.by_desc = defaultdict(list)
        for full, desc, inc, cogs, active in con.execute(
                "SELECT full_name, description, income_account, cogs_account, active FROM items"):
            if desc and desc.strip():
                self.by_desc[_norm(desc)].append((full, full.rsplit(":", 1)[-1].strip(), inc or "", cogs or "", active))
        self.cache = {}

    def find(self, memo, account):
        key = (_norm(memo), account)
        if key not in self.cache:
            cands = self.by_desc.get(key[0], [])
            if len({c[1] for c in cands}) != 1:
                self.cache[key] = ("", "")
            else:
                best = max(cands, key=lambda c: (account in (c[2], c[3]), bool(c[4])))
                self.cache[key] = (best[1], best[0])
        return self.cache[key]


def _line(r, sec, via=""):
    return {"sec": sec, "date": r["date"], "type": r["ttype"], "num": r["num"], "account": r["account"],
            "memo": r["memo"] or "", "amount": r["v"] * SECTIONS[sec][2], "name": r["name"] or "", "via": via,
            "code": "", "item": "", "qty": None, "rate": None, "tno": r["qb_trans_no"], "sid": r["sid"]}


def _account_types(con):
    """Leaf account name -> account type (the item export shows only the last part of each account name)."""
    out = {}
    for full, typ in con.execute("SELECT full_name, type FROM accounts"):
        out.setdefault(full.rsplit(":", 1)[-1].strip(), typ)
    return out


def _leaf(account):
    return (account or "").rsplit(":", 1)[-1].lstrip("*").strip()


def add_item_detail(con, groups):
    """Put item code, quantity and rate on each line, from the item-level export when it is loaded.

    Invoice and credit memo lines: each income line is paired, in order, with the item line of the same
    account and amount. Inventory adjustments: the cost line for a job is replaced by the items issued
    (one line each, quantity and cost), when they add up to the same amount."""
    lines = [l for g in groups.values() for l in g["lines"]]
    if not has_item_lines(con):
        items = ItemIndex(con)
        for l in lines:
            if l["memo"]:
                l["code"], l["item"] = items.find(l["memo"], l["account"])
        return
    types = _account_types(con)
    by_tno = defaultdict(list)
    for l in lines:
        if l["type"] in ("Invoice", "Credit Memo", "Sales Receipt", "Inventory Adjust"):
            by_tno[l["tno"]].append(l)
    rows = defaultdict(list)
    for part in _chunks(by_tno):
        for r in con.execute(
                f"""SELECT qb_trans_no, type, account, memo, item, item_code, item_desc, qty, price, amount
                    FROM item_lines WHERE qb_trans_no IN ({",".join("?" * len(part))}) AND type<>'Estimate'
                    ORDER BY id""", part):
            rows[r[0]].append(r)
    replace = {}
    for tno, jl in by_tno.items():
        il = rows.get(tno)
        if not il:
            continue
        if jl[0]["type"] == "Inventory Adjust":
            # segments: a cost line (memo = job number) followed by the stock lines issued under it
            segs, cur = [], None
            for r in il:
                if types.get(_leaf(r["account"])) in PL_TYPES:
                    cur = {"memo": r["memo"], "amount": r["amount"], "items": [], "used": False}
                    segs.append(cur)
                elif r["item_code"]:
                    if cur is None:
                        cur = {"memo": None, "amount": None, "items": [], "used": False}
                        segs.append(cur)
                    cur["items"].append(r)
            for l in sorted(jl, key=lambda x: x["sid"]):
                if l["sec"] == 0:
                    continue
                for s in segs:
                    if s["used"] or not s["items"] or s["memo"] not in (None, l["memo"]):
                        continue
                    cost = -sum(r["amount"] for r in s["items"])
                    if abs(cost - l["amount"]) < 1:
                        s["used"] = True
                        new = []
                        for r in s["items"]:
                            q = -(r["qty"] or 0)
                            new.append({**l, "code": r["item_code"], "item": r["item"], "qty": q or None,
                                        "rate": (-r["amount"] / q) if q else None, "amount": -r["amount"],
                                        "memo": r["item_desc"] or r["memo"]})
                        replace[id(l)] = new
                        break
        else:
            pool = [r for r in il if r["item_code"] and types.get(_leaf(r["account"])) in db.INCOME_TYPES]
            for l in sorted(jl, key=lambda x: x["sid"]):
                if l["sec"] != 0:
                    continue
                for k, r in enumerate(pool):
                    if _leaf(r["account"]) == _leaf(l["account"]) and abs(-r["amount"] - l["amount"]) < 0.01:
                        l["code"], l["item"] = r["item_code"], r["item"]
                        l["qty"] = -(r["qty"] or 0) if l["amount"] >= 0 else abs(r["qty"] or 0)
                        l["qty"] = l["qty"] or None
                        l["rate"] = r["price"] or None
                        if r["item_desc"] and not l["memo"]:
                            l["memo"] = r["item_desc"]
                        pool.pop(k)
                        break
    if replace:
        for g in groups.values():
            out = []
            for l in g["lines"]:
                out.extend(replace.get(id(l), [l]))
            g["lines"] = out


def _finish(groups):
    out = {}
    for key, g in groups.items():
        lines = g["lines"]
        t = [sum(l["amount"] for l in lines if l["sec"] == i) for i in range(3)]
        if not lines or all(abs(x) < 0.005 for x in t):
            continue
        cost = t[1] + t[2]
        g.update(income=t[0], cogs=t[1], other=t[2], cost=cost, profit=t[0] - cost,
                 margin=(t[0] - cost) / t[0] if abs(t[0]) > 0.005 else None,
                 first=min(l["date"] for l in lines), last=max(l["date"] for l in lines))
        g.setdefault("quote", [])
        g.setdefault("quoted", 0.0)
        g.setdefault("quoted_total", 0.0)
        out[key] = g
    return out


def _date_filter(start, end):
    where, params = "", []
    if start:
        where += " AND t.date>=?"; params.append(str(start))
    if end:
        where += " AND t.date<=?"; params.append(str(end))
    return where, params


SELECT = """SELECT s.id sid, s.trans_id, t.qb_trans_no, s.name, t.date, t.type ttype, t.num, s.memo,
                   a.full_name account, a.type, s.debit-s.credit v
            FROM splits s JOIN accounts a ON a.id=s.account_id JOIN transactions t ON t.id=s.trans_id"""


def collect_by_customer(con, start=None, end=None, jobs_only=False):
    where, params = _date_filter(start, end)
    rows = con.execute(
        f"""{SELECT} WHERE s.name<>'' AND a.type IN ({",".join("?" * len(PL_TYPES))}){where}
            ORDER BY s.name, t.date, t.id, s.id""", list(PL_TYPES) + params).fetchall()
    vendors = {r[0] for r in con.execute("SELECT full_name FROM vendors")}
    customers = {r[0] for r in con.execute("SELECT full_name FROM customers")}
    groups = {}
    for r in rows:
        name = r["name"]
        if ":" not in name and (jobs_only or (name in vendors and name not in customers)):
            continue
        cust, _, job = display(name).partition(":")
        g = groups.setdefault(name, {"title": display(name), "customer": cust, "job": job, "lines": []})
        g["lines"].append(_line(r, _section(r["type"])))
    add_item_detail(con, groups)
    return _finish(groups)


def _reference_jobs(con):
    """Invoice / credit memo transaction id -> job numbers in its Reference or P.O. field (item export)."""
    if not has_item_lines(con):
        return {}
    out = {}
    for tid, ref in con.execute(
            """SELECT DISTINCT t.id, i.ref || ' ' || i.po FROM item_lines i JOIN transactions t ON t.qb_trans_no=i.qb_trans_no
               WHERE i.type IN ('Invoice','Credit Memo','Sales Receipt') AND (i.ref LIKE '%JOB%' OR i.po LIKE '%JOB%')"""):
        nos = job_numbers(ref)
        if nos:
            out.setdefault(tid, nos)
    return out


def collect_by_jobno(con, start=None, end=None):
    """Assign each profit-and-loss line to a job number.

    Within a transaction, lines are read in order: a memo with a job number sets the current job, and the
    lines after it (an invoice's item lines after its "Estimate JOB/..:" line) belong to that job; lines
    before the first job number take the first one. An invoice with no job number in its memos goes to the
    job number in its Reference field. Cost lines with no job number whose Customer:Job name is used by
    exactly one job number elsewhere go to that job ("via job name")."""
    where, params = _date_filter(start, end)
    ref_jobs = _reference_jobs(con)
    tx_with_job = sorted({r[0] for r in con.execute("SELECT DISTINCT trans_id FROM splits WHERE memo LIKE '%JOB%/%'")}
                         | set(ref_jobs))
    groups = {}
    name_jobs = defaultdict(Counter)
    assigned_tx = set()

    def group(no):
        return groups.setdefault(no, {"title": no, "lines": [], "names": Counter(), "desc": [], "invoices": []})

    for ids in _chunks(tx_with_job):
        rows = con.execute(f"""{SELECT} WHERE s.trans_id IN ({",".join("?" * len(ids))}){where}
                               ORDER BY s.trans_id, s.id""", ids + params).fetchall()
        by_tx = defaultdict(list)
        for r in rows:
            by_tx[r["trans_id"]].append(r)
        for tid, lines in by_tx.items():
            nos = [n for r in lines for n in job_numbers(r["memo"])]
            via = ""
            if not nos and tid in ref_jobs:
                nos, via = ref_jobs[tid], "Reference field"
            if not nos:
                continue
            assigned_tx.add(tid)
            current = nos[0]
            for r in lines:
                found = job_numbers(r["memo"])
                if found:
                    current = found[0]
                    m = EST_MEMO.search(r["memo"] or "")
                    if m and m.group(1).strip() and m.group(1).strip() not in group(current)["desc"]:
                        group(current)["desc"].append(m.group(1).strip())
                if r["ttype"] in ("Invoice", "Credit Memo", "Sales Receipt") and r["num"] \
                        and r["num"] not in group(current)["invoices"] and (found or via):
                    group(current)["invoices"].append(r["num"])
                if r["type"] in PL_TYPES:
                    g = group(current)
                    g["lines"].append(_line(r, _section(r["type"]), via))
                    if r["name"]:
                        g["names"][r["name"]] += 1
                        if ":" in r["name"]:
                            name_jobs[r["name"]][current] += 1

    # cost lines on Customer:Job names that map to a single job number
    unique = {n: next(iter(c)) for n, c in name_jobs.items() if len(c) == 1}
    for part in _chunks(unique):
        rows = con.execute(
            f"""{SELECT} WHERE s.name IN ({",".join("?" * len(part))})
                  AND a.type IN ({",".join("?" * len(PL_TYPES))}){where}
                ORDER BY t.date, s.trans_id, s.id""", part + list(PL_TYPES) + params).fetchall()
        for r in rows:
            if r["trans_id"] not in assigned_tx:
                group(unique[r["name"]])["lines"].append(_line(r, _section(r["type"]), "via job name"))

    add_item_detail(con, groups)
    for g in groups.values():
        g["lines"].sort(key=lambda l: (l["sec"], l["date"], l["sid"]))
        top = g["names"].most_common(1)
        full = display(top[0][0]) if top else ""
        g["customer"], _, g["job"] = full.partition(":")
        g["description"] = "; ".join(g["desc"]) or g["job"]
    jobs = _finish(groups)
    add_quotations(con, jobs)
    return jobs


def add_quotations(con, jobs):
    """Attach each job's estimate (numbered with the job number) line by line, from the item export."""
    if not jobs or not has_item_lines(con):
        return
    types = _account_types(con)
    nums = defaultdict(list)
    for (n,) in con.execute("SELECT DISTINCT num FROM item_lines WHERE type='Estimate'"):
        found = job_numbers(n)
        if found and found[0] in jobs:
            nums[n].append(found[0])
    for part in _chunks(nums):
        for r in con.execute(
                f"""SELECT num, date, name, memo, account, item, item_code, item_desc, qty, price, amount
                    FROM item_lines WHERE type='Estimate' AND num IN ({",".join("?" * len(part))}) ORDER BY id""",
                part):
            for no in nums[r["num"]]:
                j = jobs[no]
                if not r["item_code"]:  # the estimate's own line: total and memo
                    j["quoted_total"] += r["amount"]
                    j.setdefault("quote_dates", []).append(r["date"])
                    if not j["customer"] and r["name"]:
                        j["customer"], _, j["job"] = display(r["name"]).partition(":")
                    if not j.get("description") and r["memo"]:
                        j["description"] = r["memo"]
                    continue
                kind = types.get(_leaf(r["account"]))
                amount = -r["amount"]
                j["quote"].append({"date": r["date"], "num": r["num"], "code": r["item_code"], "item": r["item"],
                                   "desc": r["item_desc"] or r["memo"], "qty": -(r["qty"] or 0) or None,
                                   "rate": r["price"] or None, "amount": amount, "account": _leaf(r["account"]),
                                   "tax": kind not in PL_TYPES})
                if kind in PL_TYPES:
                    j["quoted"] += amount


def _header(ws, row, labels, widths=None):
    for i, h in enumerate(labels, 1):
        c = ws.cell(row, i, h)
        c.font, c.fill = HEAD, HEAD_FILL
        c.alignment = Alignment(vertical="center", wrap_text=True)
    if widths:
        for i, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(i)].width = w


def _link(cell, target):
    cell.hyperlink = Hyperlink(ref=cell.coordinate, location=target)
    cell.font = Font(color="0563C1", underline="single")


def _d(iso):
    return date.fromisoformat(iso) if iso else None


def _jobno_key(no):
    m = JOB_NO.search(no)
    y = int(m.group(1)) % 100 if m else 0
    return (y, int(m.group(2)) if m else 0, no)


def _put(ws, r, values, formats=None):
    for k, v in enumerate(values, 1):
        c = ws.cell(r, k, v)
        if formats and k in formats and v is not None:
            c.number_format = formats[k]


class ItemCosts:
    """Unit cost per item code from the Item List: the Inventory Part's cost when there is one (what the
    item is bought for), otherwise the cost on any item with that code."""

    def __init__(self, con):
        self.cost = {}
        for full, cost, typ in con.execute("SELECT full_name, cost, type FROM items WHERE cost > 0"):
            code = full.rsplit(":", 1)[-1].strip()
            if code not in self.cost or typ == "Inventory Part":
                self.cost[code] = cost

    def get(self, code):
        return self.cost.get(code)


def quote_only_jobs(con, nos):
    """Cards for job numbers that so far have only a quotation (no sales or costs recorded)."""
    jobs = {}
    if not has_item_lines(con):
        return jobs
    want = set(nos)
    for (n,) in con.execute("SELECT DISTINCT num FROM item_lines WHERE type='Estimate'"):
        found = job_numbers(n)
        if found and found[0] in want and found[0] not in jobs:
            jobs[found[0]] = {"title": found[0], "lines": [], "names": Counter(), "desc": [], "invoices": [],
                              "customer": "", "job": "", "description": "", "income": 0.0, "cogs": 0.0,
                              "other": 0.0, "cost": 0.0, "profit": 0.0, "margin": None, "first": None,
                              "last": None, "quote": [], "quoted": 0.0, "quoted_total": 0.0}
    add_quotations(con, jobs)
    for j in jobs.values():
        d = sorted(x for x in j.get("quote_dates", []) if x)
        j["first"], j["last"] = (d[0], d[-1]) if d else (None, None)
    return jobs


def item_summary(j, costs):
    """Per item code: quoted qty / unit price / Item List unit cost, sold qty / unit price, issued qty / unit cost."""
    rows = {}

    def row(code, desc):
        r = rows.setdefault(code, {"code": code, "desc": desc, "qq": 0.0, "qa": 0.0, "sq": 0.0, "sa": 0.0,
                                   "iq": 0.0, "ia": 0.0})
        if not r["desc"] and desc:
            r["desc"] = desc
        return r

    for q in j["quote"]:
        if q["code"] and not q["tax"]:
            r = row(q["code"], q["desc"])
            r["qq"] += q["qty"] or 0; r["qa"] += q["amount"]
    for l in j["lines"]:
        if not l["code"]:
            continue
        r = row(l["code"], l["memo"])
        if l["sec"] == 0:
            r["sq"] += l["qty"] or 0; r["sa"] += l["amount"]
        elif l["type"] == "Inventory Adjust":
            r["iq"] += l["qty"] or 0; r["ia"] += l["amount"]
    out = []
    for r in rows.values():
        r["unit_list"] = costs.get(r["code"])
        r["q_price"] = r["qa"] / r["qq"] if r["qq"] else None
        r["q_cost"] = r["unit_list"] * r["qq"] if r["unit_list"] and r["qq"] else None
        r["q_margin"] = r["qa"] - r["q_cost"] if r["q_cost"] is not None else None
        r["s_price"] = r["sa"] / r["sq"] if r["sq"] else None
        r["unit_actual"] = r["ia"] / r["iq"] if r["iq"] else None
        r["profit"] = r["sa"] - r["ia"] if (r["sa"] or r["ia"]) else None
        out.append(r)
    return out


def _qcost(j, costs):
    """Quotation lines get the Item List unit cost; returns the quotation's total cost."""
    total = 0.0
    for q in j["quote"]:
        u = costs.get(q["code"]) if q["code"] and not q["tax"] else None
        q["unit_cost"] = u
        q["cost"] = u * q["qty"] if u and q["qty"] else None
        total += q["cost"] or 0
    j["quoted_cost"] = total
    return total


# card grid (one set of widths shared by every table on a card)
CARD_WIDTHS = [16, 42, 10, 14, 14, 16, 13, 15, 15, 22, 24, 15, 15, 15]
NC = len(CARD_WIDTHS)
LINK_FONT = Font(color="0563C1", underline="single")


class _Out:
    """Streams rows to a write-only sheet (large workbooks stay within memory) and counts them."""

    def __init__(self, ws, widths=None):
        self.ws, self.r = ws, 0
        for i, w in enumerate(widths or [], 1):
            ws.column_dimensions[get_column_letter(i)].width = w

    def row(self, values=(), fmts=None, fonts=None, fill=None, ncols=0, link=None):
        fmts, fonts = fmts or {}, fonts or {}
        n = max(len(values), ncols)
        self.r += 1
        cells = []
        for k in range(1, n + 1):
            v = values[k - 1] if k <= len(values) else None
            styled = (k in fmts and v is not None) or k in fonts or fill is not None or (link and link[0] == k)
            if not styled:
                cells.append(v)
                continue
            c = WriteOnlyCell(self.ws, v)
            if k in fmts and v is not None:
                c.number_format = fmts[k]
            if k in fonts:
                c.font = fonts[k]
            if fill is not None:
                c.fill = fill
            if link and link[0] == k:
                c.hyperlink = Hyperlink(ref=f"{get_column_letter(k)}{self.r}", location=link[1])
                c.font = LINK_FONT
            cells.append(c)
        self.ws.append(cells)
        return self.r

    def header(self, labels):
        return self.row(labels, fonts={k: HEAD for k in range(1, len(labels) + 1)}, fill=HEAD_FILL)


def _card_sheet(by, key):
    if by != "jobno":
        return "Cost cards"
    y = _jobno_key(key)[0]
    return f"Cards 20{y:02d}" if y >= 20 else "Cards older"


def build(con, company="", currency="", start=None, end=None, jobs_only=False, by="jobno", job=None,
          all_quotes=False):
    """all_quotes (by jobno): also give a card to every job number that so far has only a quotation."""
    if by == "jobno":
        jobs = collect_by_jobno(con, start, end)
        if job:
            want = job_numbers(job) or [job.strip().upper()]
            jobs = {k: v for k, v in jobs.items() if k in want}
            jobs.update({k: v for k, v in quote_only_jobs(con, want).items() if k not in jobs})
        elif all_quotes and has_item_lines(con):
            nos = {n for (num,) in con.execute("SELECT DISTINCT num FROM item_lines WHERE type='Estimate'")
                   for n in job_numbers(num)[:1]} - set(jobs)
            qo = quote_only_jobs(con, nos)
            if start or end:
                qo = {k: v for k, v in qo.items() if v["first"] and (not start or v["first"] >= str(start))
                      and (not end or v["first"] <= str(end))}
            jobs.update(qo)
    else:
        jobs = collect_by_customer(con, start, end, jobs_only)
    order = sorted(jobs, key=_jobno_key) if by == "jobno" else sorted(jobs, key=lambda n: -jobs[n]["cost"])
    period = f"{start or 'start'} to {end or 'latest'}" if (start or end) else "all dates"
    costs = ItemCosts(con)
    for k in order:
        jobs[k].setdefault("quote", [])
        jobs[k].setdefault("quoted", 0.0); jobs[k].setdefault("quoted_total", 0.0)
        _qcost(jobs[k], costs)
    quotes = by == "jobno" and any(jobs[k]["quote"] for k in order)
    M = MONEY

    wb = Workbook(write_only=True)
    summary = _Out(wb.create_sheet("Summary"))
    sheet_names = []
    for k in order:
        n = _card_sheet(by, k)
        if n not in sheet_names:
            sheet_names.append(n)
    card_out = {n: _Out(wb.create_sheet(n), CARD_WIDTHS) for n in (sheet_names or ["Cost cards"])}
    lines_out = _Out(wb.create_sheet("All lines"),
                     [16, 34, 30, 14, 12, 16, 14, 34, 16, 34, 46, 9, 14, 14, 16, 34, 16])
    quote_out = _Out(wb.create_sheet("Quotation lines"),
                     [16, 34, 30, 14, 12, 16, 34, 46, 9, 14, 16, 14, 16, 16, 24, 8]) if quotes else None

    # ---- Cost cards
    anchor = {}
    for key in order:
        j = jobs[key]
        sname = _card_sheet(by, key)
        out = card_out[sname]
        head = f"COST CARD  ·  {j['title']}" + (f"  ·  {j['customer']}" if by == "jobno" and j["customer"] else "")
        anchor[key] = f"'{sname}'!A{out.row([head], fonts={1: Font(bold=True, size=13, color=NAVY)}, fill=TITLE_FILL, ncols=NC)}"
        info = [company, currency, period]
        if by == "jobno":
            if j["job"]:
                info.append(f"QuickBooks job: {j['job']}")
            if j["invoices"]:
                info.append("invoices: " + ", ".join(j["invoices"]))
        else:
            info.append(f"customer: {j['customer']}" + (f" · job: {j['job']}" if j["job"] else ""))
        if j["first"]:
            info.append(f"activity {j['first']} to {j['last']}")
        out.row([" · ".join(x for x in info if x)], fonts={1: Font(italic=True, color="666666")})
        if by == "jobno" and j.get("description"):
            out.row([f"Description: {j['description']}"], fonts={1: Font(italic=True)})
        if not j["lines"]:
            out.row(["Quotation only: no sales or costs recorded for this job yet."],
                    fonts={1: Font(italic=True, color="B03A2E")})
        out.row()
        rows = [("Income", "income"), ("Cost of sales", "cogs"), ("Other costs", "other"), ("Total cost", "cost"),
                ("Profit", "profit")]
        if j["quote"]:
            rows = [("Quoted (before tax)", "quoted"), ("Quoted total (with tax)", "quoted_total"),
                    ("Quoted items at Item List cost", "quoted_cost")] + rows
        for label, k in rows:
            bold = k in ("cost", "profit")
            out.row([None, label, None, None, None, round(j[k], 2)], fmts={6: M}, fonts={2: BOLD, 6: BOLD} if bold else None)
        out.row([None, "Margin", None, None, None, j["margin"] if j["margin"] is not None else "—"], fmts={6: "0.0%"})
        out.row()
        if j["lines"]:
            out.header(["Section", "Account", "Lines", "", "", "Amount"])
            for i, (title, _, _) in enumerate(SECTIONS):
                acc = defaultdict(lambda: [0.0, 0])
                for l in j["lines"]:
                    if l["sec"] == i:
                        acc[l["account"]][0] += l["amount"]; acc[l["account"]][1] += 1
                for a, (v, n) in sorted(acc.items(), key=lambda x: -abs(x[1][0])):
                    out.row([title, a, n, None, None, round(v, 2)], fmts={6: M})
            out.row()
            summ = item_summary(j, costs)
            if summ:
                out.row(["Item summary: unit selling price and unit cost"], fonts={1: BOLD}, fill=SUB_FILL, ncols=NC)
                out.header(["Item code", "Description", "Qty quoted", "Quoted unit price", "Unit cost (Item List)",
                            "Quoted amount", "Quoted margin", "Qty sold", "Unit selling price", "Sales",
                            "Qty issued", "Unit cost (actual)", "Cost (actual)", "Profit (actual)"])
                for s in summ:
                    out.row([s["code"], s["desc"], s["qq"] or None, s["q_price"], s["unit_list"],
                             round(s["qa"], 2) if s["qa"] else None, s["q_margin"], s["sq"] or None, s["s_price"],
                             round(s["sa"], 2) if s["sa"] else None, s["iq"] or None, s["unit_actual"],
                             round(s["ia"], 2) if s["ia"] else None, s["profit"]],
                            fmts={3: QTY, 4: M, 5: M, 6: M, 7: M, 8: QTY, 9: M, 10: M, 11: QTY, 12: M, 13: M, 14: M})
                out.row()
            out.header(["Item code", "Description / memo", "Qty", "Unit selling price", "Unit cost", "Amount",
                        "Date", "Type", "Num", "Account", "Name"])
            for i, (title, _, _) in enumerate(SECTIONS):
                sec = [l for l in j["lines"] if l["sec"] == i]
                if not sec:
                    continue
                out.row([title], fonts={1: BOLD}, fill=SUB_FILL, ncols=NC)
                for l in sec:
                    sell, cost = (l["rate"], None) if l["sec"] == 0 else (None, l["rate"])
                    out.row([l["code"], l["memo"], l["qty"], sell, cost, round(l["amount"], 2), _d(l["date"]),
                             l["type"], l["num"], l["account"],
                             display(l["name"]) + (f" ({l['via']})" if l["via"] else "")],
                            fmts={3: QTY, 4: M, 5: M, 6: M, 7: "dd/mm/yyyy"})
                out.row([None, f"Total {title.lower()}", None, None, None, round(sum(l["amount"] for l in sec), 2)],
                        fmts={6: M}, fonts={2: BOLD, 6: BOLD})
        if j["quote"]:
            out.row()
            out.row([f"Quotation (estimate {', '.join(sorted({q['num'] for q in j['quote']}))})"], fonts={1: BOLD},
                    fill=QUOTE_FILL, ncols=NC)
            out.header(["Item code", "Description", "Qty", "Unit selling price", "Unit cost (Item List)", "Amount",
                        "Date", "Estimate", "Cost (Item List)", "Margin", "Item", "Account"])
            for q in j["quote"]:
                margin = q["amount"] - q["cost"] if q["cost"] is not None else None
                out.row([q["code"], q["desc"], q["qty"], q["rate"], q["unit_cost"], round(q["amount"], 2),
                         _d(q["date"]), q["num"], q["cost"], margin, q["item"], q["account"]],
                        fmts={3: QTY, 4: M, 5: M, 6: M, 7: "dd/mm/yyyy", 9: M, 10: M})
            for label, k in (("Quoted before tax", "quoted"), ("Quoted total with tax", "quoted_total"),
                             ("Cost of quoted items (Item List)", "quoted_cost")):
                out.row([None, label, None, None, None, round(j[k], 2)], fmts={6: M}, fonts={2: BOLD, 6: BOLD})
        out.row(["Back to Summary"], link=(1, "'Summary'!A1"))
        out.row(); out.row()
        out.ws.row_breaks.append(Break(id=out.r - 1))
    for o in card_out.values():
        o.ws.page_setup.orientation = "landscape"
        o.ws.page_setup.fitToWidth = 1
        o.ws.page_setup.fitToHeight = 0
        o.ws.sheet_properties.pageSetUpPr.fitToPage = True

    # ---- Summary
    what = ("job numbers (sales and costs carrying the job number in QuickBooks"
            + (", plus every job number that so far has only a quotation)" if all_quotes else ")")
            if by == "jobno" else "customers/jobs, from every income and cost line tagged with the customer or job")
    if by == "jobno":
        lead = ["Job No", "Customer", "QuickBooks job", "Description", "Invoices", "Status"]
        widths = [15, 34, 30, 34, 22, 15]
    else:
        lead = ["Customer:Job", "Customer", "Job", "Kind"]
        widths = [46, 34, 30, 10]
    money_keys = (["quoted", "quoted_cost"] if quotes else []) + ["income", "cogs", "other", "cost", "profit"]
    labels = {"quoted": "Quoted (before tax)", "quoted_cost": "Quoted items at Item List cost", "income": "Income",
              "cogs": "Cost of sales", "other": "Other costs", "cost": "Total cost", "profit": "Profit"}
    nums = [labels[k] for k in money_keys] + ["Margin", "First date", "Last date", "Lines"]
    for i, w in enumerate(widths + [16] * len(money_keys) + [9, 12, 12, 8], 1):
        summary.ws.column_dimensions[get_column_letter(i)].width = w
    summary.row([f"Job cost cards · {company}"], fonts={1: Font(bold=True, size=14, color=NAVY)})
    summary.row([f"{currency} · {period} · {len(order)} {what}. Click a job to open its cost card."],
                fonts={1: Font(italic=True, color="666666")})
    summary.row()
    summary.header(lead + nums)
    n0 = len(lead) + 1
    nm = len(money_keys)
    fm = {k: M for k in range(n0, n0 + nm)}
    fm.update({n0 + nm: "0.0%", n0 + nm + 1: "dd/mm/yyyy", n0 + nm + 2: "dd/mm/yyyy"})
    for key in order:
        j = jobs[key]
        if by == "jobno":
            vals = [j["title"], j["customer"], j["job"], j.get("description", ""), ", ".join(j["invoices"]),
                    "Active" if j["lines"] else "Quotation only"]
        else:
            vals = [j["title"], j["customer"], j["job"], "Job" if j["job"] else "Customer"]
        vals += [round(j.get(f, 0.0), 2) for f in money_keys]
        vals += [j["margin"], _d(j["first"]), _d(j["last"]), len(j["lines"])]
        summary.row(vals, fmts=fm, link=(1, anchor[key]))
    last = summary.r
    tot = ["TOTAL"] + [None] * (n0 - 2) + [f"=SUBTOTAL(9,{get_column_letter(k)}5:{get_column_letter(k)}{last})"
                                           for k in range(n0, n0 + nm)]
    summary.row(tot, fmts={k: M for k in range(n0, n0 + nm)}, fonts={k: BOLD for k in [1] + list(range(n0, n0 + nm))})
    summary.ws.auto_filter.ref = f"A4:{get_column_letter(n0 + nm + 3)}{max(last, 5)}"
    summary.ws.freeze_panes = "B5"

    # ---- All lines
    first = ["Job No", "Customer", "QuickBooks job"] if by == "jobno" else ["Customer:Job", "Customer", "Job"]
    lines_out.header(first + ["Section", "Date", "Type", "Num", "Account", "Item code", "Item", "Description / memo",
                              "Qty", "Unit selling price", "Unit cost", "Amount", "Name on line", "Matched"])
    for key in order:
        j = jobs[key]
        for l in j["lines"]:
            sell, cost = (l["rate"], None) if l["sec"] == 0 else (None, l["rate"])
            lines_out.row([j["title"], j["customer"], j["job"], SECTIONS[l["sec"]][0], _d(l["date"]), l["type"],
                           l["num"], l["account"], l["code"], l["item"], l["memo"], l["qty"], sell, cost,
                           round(l["amount"], 2), display(l["name"]),
                           l["via"] or ("job number" if by == "jobno" else "name")],
                          fmts={5: "dd/mm/yyyy", 12: QTY, 13: M, 14: M, 15: M})
    lines_out.ws.auto_filter.ref = f"A1:Q{max(lines_out.r, 1)}"
    lines_out.ws.freeze_panes = "A2"

    # ---- Quotation lines
    if quote_out:
        quote_out.header(["Job No", "Customer", "QuickBooks job", "Estimate", "Date", "Item code", "Item",
                          "Description", "Qty", "Unit selling price", "Amount", "Unit cost (Item List)",
                          "Cost (Item List)", "Margin", "Account", "Tax line"])
        for key in order:
            j = jobs[key]
            for q in j["quote"]:
                quote_out.row([j["title"], j["customer"], j["job"], q["num"], _d(q["date"]), q["code"], q["item"],
                               q["desc"], q["qty"], q["rate"], round(q["amount"], 2), q["unit_cost"], q["cost"],
                               (q["amount"] - q["cost"]) if q["cost"] is not None else None, q["account"],
                               "yes" if q["tax"] else ""],
                              fmts={5: "dd/mm/yyyy", 9: QTY, 10: M, 11: M, 12: M, 13: M, 14: M})
        quote_out.ws.auto_filter.ref = f"A1:P{max(quote_out.r, 1)}"
        quote_out.ws.freeze_panes = "A2"
    return wb, jobs


def _formats(ws, formats):
    for col, fmt in formats.items():
        for (c,) in ws.iter_rows(min_row=2, min_col=col, max_col=col):
            c.number_format = fmt


def to_bytes(wb):
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


if __name__ == "__main__":
    import os
    import app as webapp  # loads .env settings (company, currency)

    ap = argparse.ArgumentParser()
    ap.add_argument("out", nargs="?", default="job-cost-cards.xlsx")
    ap.add_argument("--by", choices=("jobno", "customer"), default="jobno")
    ap.add_argument("--start"); ap.add_argument("--end")
    ap.add_argument("--jobs-only", action="store_true", help="with --by customer: only Customer:Job names")
    ap.add_argument("--all-quotes", action="store_true",
                    help="with --by jobno: also a card for every job number that so far has only a quotation")
    ap.add_argument("--job", help="with --by jobno: only this job number (also works for a job that has only a quotation)")
    a = ap.parse_args()
    con = db.connect()
    wb, jobs = build(con, webapp.COMPANY, webapp.CURRENCY, a.start, a.end, a.jobs_only, a.by, a.job, a.all_quotes)
    wb.save(a.out)
    tot = {k: sum(j.get(k, 0.0) for j in jobs.values()) for k in ("income", "cogs", "other", "profit", "quoted")}
    print(f"{len(jobs)} cost cards -> {os.path.abspath(a.out)}")
    print("  income {income:,.2f}  cost of sales {cogs:,.2f}  other costs {other:,.2f}  profit {profit:,.2f}"
          "  quoted {quoted:,.2f}".format(**tot))
    lines = [l for j in jobs.values() for l in j["lines"]]
    inc = [l for l in lines if l["sec"] == 0]
    cogs = [l for l in lines if l["sec"] == 1 and l["type"] == "Inventory Adjust"]
    print(f"  income lines with item: {sum(bool(l['code']) for l in inc)}/{len(inc)};"
          f" stock-issue lines with item: {sum(bool(l['code']) for l in cogs)}/{len(cogs)};"
          f" jobs with a quotation: {sum(bool(j['quote']) for j in jobs.values())};"
          f" quotation lines: {sum(len(j['quote']) for j in jobs.values())}")
