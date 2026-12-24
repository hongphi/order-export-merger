"""Merge order exports from five sales channels into one checked workbook.

Usage:  python merge_orders.py
Reads every file in ./input and writes ./output/orders_merged.xlsx and .csv
The files in ./input are never changed.
"""
import csv
import json
import re
from datetime import date, datetime
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

HERE = Path(__file__).parent
FIELDS = ["channel", "order_id", "order_date", "updated", "customer", "email", "sku",
          "qty", "unit_price", "shipping", "total", "currency", "status"]

# One entry per channel. To add a channel, add a block here.
# "columns" follows the order: id, date, updated, customer, email, sku, qty, price, shipping, total, status
CHANNELS = {
    "Web store": dict(file="web_store.csv", encoding="utf-8", delimiter=",", date="%Y-%m-%d %H:%M:%S", currency="USD",
        columns=["Order", "Created at", "Updated at", "Customer", "Email", "SKU", "Qty", "Unit Price", "Shipping", "Total", "Status"]),
    "Marketplace US": dict(file="marketplace_us.csv", encoding="cp1252", delimiter=",", date="%m/%d/%Y", currency="USD",
        columns=["order-id", "purchase-date", "last-update", "buyer-name", "buyer-email", "sku", "quantity", "item-price", "shipping-price", "order-total", "order-status"]),
    "Marketplace EU": dict(file="marketplace_eu.csv", encoding="utf-8-sig", delimiter=";", date="%d.%m.%Y", currency="EUR", decimal_comma=True,
        columns=["Bestellnummer", "Datum", "Aktualisiert", "Kunde", "E-Mail", "Artikel", "Menge", "Einzelpreis", "Versand", "Gesamt", "Status"]),
    "Wholesale": dict(file="wholesale.xlsx", header_row=4, date=None, currency="USD",
        columns=["PO Number", "PO Date", "Last Change", "Account", "Contact Email", "Item", "Units", "Unit Cost", "Freight", "Amount Due", "State"]),
    "Mobile app": dict(file="mobile_app.json", date="%Y-%m-%d", currency="USD"),
}
STATUS = {"completed": "Completed", "shipped": "Completed", "abgeschlossen": "Completed", "done": "Completed",
          "refunded": "Refunded", "refund issued": "Refunded", "erstattet": "Refunded",
          "cancelled": "Cancelled", "canceled": "Cancelled", "storniert": "Cancelled"}


def read_rows(cfg):
    """Return raw rows as lists, always in the same column order."""
    path = HERE / "input" / cfg["file"]
    if path.suffix == ".json":
        orders = json.loads(path.read_text(encoding="utf-8"))["orders"]
        return [[o["id"], o["placed"], o["updated"], o["customer"]["name"], o["customer"]["email"], o["item"]["sku"],
                 o["item"]["qty"], o["item"]["price_cents"] / 100, o["shipping_cents"] / 100, o["total_cents"] / 100,
                 o["status"]] for o in orders]
    if path.suffix == ".xlsx":
        table = list(load_workbook(path, data_only=True).active.iter_rows(min_row=cfg["header_row"], values_only=True))
    else:
        with open(path, encoding=cfg["encoding"], newline="") as f:
            table = list(csv.reader(f, delimiter=cfg["delimiter"]))
    header = [str(h).strip() for h in table[0]]
    missing = [c for c in cfg["columns"] if c not in header]
    if missing:
        raise SystemExit(f"{cfg['file']}: expected column(s) not found: {missing}")
    order = [header.index(c) for c in cfg["columns"]]
    return [[row[i] if i < len(row) else None for i in order] for row in table[1:]]


def to_date(value, fmt):
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    try:
        return datetime.strptime(str(value).strip(), fmt).date()
    except (ValueError, TypeError):
        return None


def to_number(value, decimal_comma=False):
    if isinstance(value, (int, float)):
        return float(value)
    text = re.sub(r"[^\d.,\-]", "", str(value or ""))
    text = text.replace(".", "").replace(",", ".") if decimal_comma else text.replace(",", "")
    try:
        return float(text)
    except ValueError:
        return None


def clean(value):
    return re.sub(r"\s+", " ", str(value or "")).strip()


def normalise(channel, cfg, raw):
    oid, placed, updated, customer, email, sku, qty, price, ship, total, status = raw
    num = lambda v: to_number(v, cfg.get("decimal_comma", False))
    return dict(channel=channel, order_id=clean(oid), order_date=to_date(placed, cfg["date"]),
                updated=to_date(updated, cfg["date"]), customer=clean(customer), email=clean(email).lower(),
                sku=clean(sku).upper(), qty=num(qty), unit_price=num(price), shipping=num(ship), total=num(total),
                currency=cfg["currency"], status=STATUS.get(clean(status).lower(), f"Unknown: {clean(status)}"))


def find_issues(o):
    issues = []
    if o["order_date"] is None:
        issues.append("Date not readable")
    if not o["email"]:
        issues.append("Missing email")
    if o["status"].startswith("Unknown"):
        issues.append("Status not recognised")
    numbers = [o["qty"], o["unit_price"], o["shipping"], o["total"]]
    if None in numbers:
        issues.append("Number not readable")
    else:
        if o["qty"] <= 0:
            issues.append("Quantity is zero or negative")
        if abs(o["qty"] * o["unit_price"] + o["shipping"] - o["total"]) > 0.01:
            issues.append("Total does not add up")
    return issues


# ---------- Excel output ----------
def write_sheet(wb, title, headers, rows, formats=None, widths=None):
    ws = wb.create_sheet(title)
    ws.append(headers)
    for row in rows:
        ws.append(row)
    for cell in ws[1]:
        cell.font = Font(name="Arial", bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="1F3A4D")
        cell.alignment = Alignment(vertical="center")
    for col, header in enumerate(headers, 1):
        letter = get_column_letter(col)
        longest = max([len(str(header))] + [len(str(r[col - 1] or "")) for r in rows[:400]])
        ws.column_dimensions[letter].width = min(max(longest + 3, 11), 48)
        for cell in ws[letter][1:]:
            cell.font = Font(name="Arial", size=10)
            if formats and header in formats:
                cell.number_format = formats[header]
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    return ws


def write_summary(ws, title, note, lines):
    ws.title = "Summary"
    ws["A1"], ws["A2"] = title, note
    ws["A1"].font = Font(name="Arial", bold=True, size=14)
    ws["A2"].font = Font(name="Arial", italic=True, size=10, color="666666")
    for r, (label, value, fmt) in enumerate(lines, 4):
        ws.cell(r, 1, label).font = Font(name="Arial", size=11, bold=value is None)
        cell = ws.cell(r, 2, value)
        cell.font = Font(name="Arial", size=11)
        cell.number_format = fmt or "#,##0"
    ws.column_dimensions["A"].width = 52
    ws.column_dimensions["B"].width = 18


def main():
    kept, removed, audit = {}, [], []
    for channel, cfg in CHANNELS.items():
        rows, skipped, dup = read_rows(cfg), 0, 0
        for raw in rows:
            # Blank lines and "TOTAL" footers are not orders
            if not clean(raw[0]) or clean(raw[0]).upper() == "TOTAL":
                skipped += 1
                continue
            o = normalise(channel, cfg, raw)
            key = (channel, o["order_id"])
            if key not in kept:
                kept[key] = o
                continue
            # Same order exported twice: keep the version updated last
            dup += 1
            old = kept[key]
            newer = (o["updated"] or date.min) > (old["updated"] or date.min)
            winner, loser = (o, old) if newer else (old, o)
            kept[key] = winner
            reason = "Exact duplicate" if winner == loser else f"Older version (kept: {winner['status']}, updated {winner['updated']})"
            removed.append([loser[f] for f in FIELDS] + [reason])
        audit.append([channel, cfg["file"], len(rows), skipped, dup, sum(k[0] == channel for k in kept)])

    orders = sorted(kept.values(), key=lambda o: (o["order_date"] or date.max, o["channel"], o["order_id"]))
    out_rows, review = [], []
    for o in orders:
        issues = find_issues(o)
        out_rows.append([o[f] for f in FIELDS] + ["Yes" if issues else "No"])
        review += [[o["channel"], o["order_id"], issue, o["qty"], o["unit_price"], o["shipping"], o["total"], o["email"]] for issue in issues]

    wb = Workbook()
    money, day = "#,##0.00", "yyyy-mm-dd"
    fmt = {"unit_price": money, "shipping": money, "total": money, "order_date": day, "updated": day}
    n = len(out_rows) + 1
    revenue = lambda cur: f'=SUMIFS(Orders!K2:K{n},Orders!L2:L{n},"{cur}",Orders!M2:M{n},"Completed",Orders!N2:N{n},"No")'
    a = len(audit) + 1
    write_summary(wb.active, "Order merge summary", "Sample project with fictional data. Totals exclude refunded, cancelled and flagged orders.", [
        ("Rows read from all files", f"=SUM('Row check'!C2:C{a})", None),
        ("Blank lines and footers skipped", f"=SUM('Row check'!D2:D{a})", None),
        ("Duplicate exports removed", "=COUNTA('Duplicates removed'!B:B)-1", None),
        ("Unique orders", f"=COUNTA(Orders!B2:B{n})", None),
        ("Orders that need a person to check", f'=COUNTIF(Orders!N2:N{n},"Yes")', None),
        ("Rows unaccounted for (must be 0)", "=B4-B5-B6-B7", "0"),
        ("Completed revenue, USD", revenue("USD"), money),
        ("Completed revenue, EUR", revenue("EUR"), money)])
    write_sheet(wb, "Orders", FIELDS + ["needs_review"], out_rows, fmt)
    write_sheet(wb, "Needs review", ["channel", "order_id", "issue", "qty", "unit_price", "shipping", "total", "email"], review, fmt)
    write_sheet(wb, "Duplicates removed", FIELDS + ["reason"], removed, fmt)
    write_sheet(wb, "Row check", ["Channel", "File", "Rows read", "Skipped", "Duplicates", "Unique orders", "Difference"],
                [r + [f"=C{i}-D{i}-E{i}-F{i}"] for i, r in enumerate(audit, 2)])
    out = HERE / "output"
    out.mkdir(exist_ok=True)
    wb.save(out / "orders_merged.xlsx")
    with open(out / "orders_merged.csv", "w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f)
        w.writerow(FIELDS + ["needs_review"])
        w.writerows(out_rows)
    print(f"{sum(r[2] for r in audit)} rows read -> {len(orders)} unique orders, {len(removed)} duplicates removed, "
          f"{len({(r[0], r[1]) for r in review})} orders to review")


if __name__ == "__main__":
    main()
