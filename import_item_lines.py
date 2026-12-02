"""Load item-level lines (estimates, invoices, sales receipts, credit memos, inventory adjustments) into books.db.

  python import_item_lines.py [path.xlsx]

Export in QuickBooks Desktop: Reports > Custom Reports > Transaction Detail, Dates All; columns Trans #, Type,
Date, Num, P. O. #, Name, Memo, Item, Item Description, Account, Qty, Sales Price, Debit, Credit (plus any custom
fields such as Reference); Filters: Transaction Type = Estimate, Invoice, Sales Receipt, Credit Memo, Inventory
Adjustment and Posting Status = Either (estimates are non-posting). Excel > new workbook, save as .xlsx in
qb-export/ (name containing "Item_Lines"). Re-running replaces the table.
"""
import glob
import os
import sys
from datetime import datetime

import db
from importer import EXPORT_DIR, clean_name, num


SCHEMA = """
CREATE TABLE IF NOT EXISTS item_lines(
  id INTEGER PRIMARY KEY, qb_trans_no INTEGER, type TEXT, date TEXT, num TEXT, po TEXT, ref TEXT, name TEXT,
  memo TEXT, item TEXT, item_code TEXT, item_desc TEXT, account TEXT, qty REAL, price REAL, amount REAL);
CREATE INDEX IF NOT EXISTS ix_item_lines_tno ON item_lines(qb_trans_no);
CREATE INDEX IF NOT EXISTS ix_item_lines_num ON item_lines(type, num);
"""


def split_item(text):
    """'Access Control:ACS-001 (Exit Switch steel)' -> ('Access Control:ACS-001', 'ACS-001')."""
    text = (text or "").strip()
    if not text:
        return "", ""
    full = text
    if text.endswith(")"):  # drop the trailing "(description)", which may itself contain brackets
        depth = 0
        for i in range(len(text) - 1, -1, -1):
            depth += {")": 1, "(": -1}.get(text[i], 0)
            if depth == 0:
                full = text[:i].strip() or text
                break
    return full, full.rsplit(":", 1)[-1].strip()


def find_file():
    files = sorted(glob.glob(os.path.join(EXPORT_DIR, "*Item_Lines*.xlsx")))
    return files[-1] if files else None


def load(con, path):
    import openpyxl

    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    ws = wb["Sheet1"] if "Sheet1" in wb.sheetnames else wb.worksheets[-1]
    rows = ws.iter_rows(values_only=True)
    header = next(rows)
    col = {str(h).strip(): i for i, h in enumerate(header) if h}
    need = ["Trans #", "Type", "Date", "Num", "Name", "Memo", "Item", "Account", "Debit", "Credit"]
    missing = [n for n in need if n not in col]
    if missing:
        sys.exit(f"{os.path.basename(path)} is missing columns: {missing}")

    def get(r, name):
        i = col.get(name)
        return r[i] if i is not None and i < len(r) else None

    con.executescript(SCHEMA)
    con.execute("DELETE FROM item_lines")
    batch, n = [], 0
    for r in rows:
        tno = get(r, "Trans #")
        if tno in (None, "") or not get(r, "Account"):
            continue
        d = get(r, "Date")
        d = d.date().isoformat() if isinstance(d, datetime) else (
            datetime.strptime(str(d), "%d/%m/%Y").date().isoformat() if d else None)
        full, code = split_item(get(r, "Item"))
        refs = [str(get(r, k) or "").strip() for k in ("Reference :", "Reference")]
        batch.append((int(tno), get(r, "Type") or "", d, str(get(r, "Num") or ""), str(get(r, "P. O. #") or ""),
                      " ".join(x for x in refs if x), clean_name(get(r, "Name")), str(get(r, "Memo") or ""),
                      full, code, str(get(r, "Item Description") or ""), str(get(r, "Account") or ""),
                      num(get(r, "Qty")), num(get(r, "Sales Price")), num(get(r, "Debit")) - num(get(r, "Credit"))))
        n += 1
        if len(batch) >= 5000:
            con.executemany("INSERT INTO item_lines(qb_trans_no, type, date, num, po, ref, name, memo, item, item_code,"
                            " item_desc, account, qty, price, amount) VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)", batch)
            batch.clear()
    if batch:
        con.executemany("INSERT INTO item_lines(qb_trans_no, type, date, num, po, ref, name, memo, item, item_code,"
                        " item_desc, account, qty, price, amount) VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)", batch)
    con.commit()
    return n


if __name__ == "__main__":
    path = sys.argv[1] if len(sys.argv) > 1 else find_file()
    if not path:
        sys.exit("No *Item_Lines*.xlsx in " + EXPORT_DIR)
    con = db.connect()
    print(f"reading {os.path.basename(path)} (a few minutes for a large file)...")
    n = load(con, path)
    print(f"item lines: {n}")
    for t, c, i in con.execute("SELECT type, COUNT(*), SUM(item<>'') FROM item_lines GROUP BY type"):
        print(f"  {t}: {c} lines, {i} with an item")
