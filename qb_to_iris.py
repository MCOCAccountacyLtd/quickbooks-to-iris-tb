#!/usr/bin/env python3
"""Turn a QuickBooks Online trial balance into an IRIS import CSV.

    python qb_to_iris.py TB_FILE [--codes FILE ...] [--out FILE] [--year-end DD/MM/YYYY]

It stops, and writes nothing, if the trial balance does not balance or if any
account with a balance has no IRIS code.
"""
import argparse
import csv
import datetime as dt
import re
import sys
from collections import OrderedDict
from decimal import Decimal, InvalidOperation
from pathlib import Path

DEFAULT_CODES = Path(__file__).resolve().parent / "codes" / "starter_codes.csv"
DATE_FORMATS = ("%d %b %Y", "%d %B %Y", "%d/%m/%Y", "%B %d %Y", "%b %d %Y", "%Y-%m-%d")


class TBError(Exception):
    """A problem the user needs to fix before the file can be built."""


def read_rows(path):
    path = Path(path)
    if path.suffix.lower() == ".xlsx":
        try:
            import openpyxl
        except ImportError:
            raise TBError("Reading .xlsx needs openpyxl. Run: pip install openpyxl")
        sheet = openpyxl.load_workbook(path, data_only=True).worksheets[0]
        return [list(r) for r in sheet.iter_rows(values_only=True)]
    if path.suffix.lower() == ".csv":
        with open(path, newline="", encoding="utf-8-sig") as f:
            return list(csv.reader(f))
    raise TBError(f"{path.name}: use a .xlsx or .csv file")


def text(value):
    return "" if value is None else str(value).strip()


def money(value, account):
    raw = text(value)
    if raw in ("", "-"):
        return Decimal(0)
    s = re.sub(r"[£,\s]", "", raw)
    negative = s.startswith("(") and s.endswith(")")
    try:
        amount = Decimal(s.strip("()")).quantize(Decimal("0.01"))
    except InvalidOperation:
        raise TBError(f"{account}: can't read the amount '{raw}'")
    return -amount if negative else amount


def parse_date(value):
    s = re.sub(r"(?i)^as (of|at)\s*", "", text(value)).replace(",", "").strip()
    for fmt in DATE_FORMATS:
        try:
            return dt.datetime.strptime(s, fmt).date()
        except ValueError:
            pass
    return None


def parse_tb(path):
    """Return (company, year_end, [(account, net)]). Net is debit minus credit."""
    rows = read_rows(path)
    company, year_end, header = None, None, None
    for i, row in enumerate(rows[:20]):
        cells = [text(c) for c in row]
        lower = [c.lower() for c in cells]
        if "debit" in lower and "credit" in lower:
            header, debit, credit = i, lower.index("debit"), lower.index("credit")
            break
        first = next((c for c in cells if c), None)
        if first:
            company = company or first
            year_end = year_end or parse_date(first)
    if header is None:
        raise TBError("Can't find a row with Debit and Credit headings")

    accounts = []
    for row in rows[header + 1:]:
        name = text(row[0]) if row else ""
        if name.upper() == "TOTAL":
            break
        if not name:
            continue
        row = list(row) + [None] * (max(debit, credit) + 1 - len(row))
        accounts.append((name, money(row[debit], name) - money(row[credit], name)))
    if not accounts:
        raise TBError("No accounts found under the Debit and Credit headings")
    difference = sum(net for _, net in accounts)
    if difference:
        raise TBError(f"The trial balance is out by {difference}")
    return company, year_end, accounts


def load_codes(paths):
    """Later files win, so a client's own list can override the starter list."""
    codes = {}
    for path in paths:
        with open(path, newline="", encoding="utf-8-sig") as f:
            reader = csv.DictReader(f)
            missing = {"account", "code", "description"} - set(reader.fieldnames or [])
            if missing:
                raise TBError(f"{path}: missing column(s) {', '.join(sorted(missing))}")
            for row in reader:
                name, code = text(row["account"]), text(row["code"]).replace(" ", "")
                if not name:
                    continue
                if not re.fullmatch(r"\d+(/\d+)?", code):
                    raise TBError(f"{path}: '{name}' has a bad code '{code}'. Use 27 or 966/1")
                codes[name.lower()] = {
                    "code": code,
                    "description": text(row["description"]),
                    "name_line": text(row.get("name_line")),
                }
    return codes


def clean(value):
    """IRIS descriptions: letters, numbers and single spaces only."""
    return " ".join(re.sub(r"[^A-Za-z0-9 ]+", "", value.replace(":", " ")).split())


def build(accounts, codes, keep_zero=False):
    missing = [(n, v) for n, v in accounts if n.lower() not in codes and (v or keep_zero)]
    if missing:
        lines = "\n".join(f"  {n}  {v}" for n, v in missing)
        raise TBError(f"No IRIS code for:\n{lines}\nAdd them to a codes file and pass it with --codes")

    plain, grouped = [], OrderedDict()
    for name, net in accounts:
        if not net and not keep_zero:
            continue
        entry = codes[name.lower()]
        main, _, sub = entry["code"].partition("/")
        if sub:
            grouped.setdefault(main, []).append((int(sub), name, net, entry))
        else:
            plain.append((int(main), [[main, clean(name), net]]))
    blocks = plain
    for main, items in grouped.items():
        lines = [[main, clean(items[0][3]["description"]), ""]]
        for sub, name, net, entry in sorted(items, key=lambda x: x[0]):
            if entry["name_line"]:
                lines.append([f"/{sub}", clean(name), ""])
                lines.append(["", clean(entry["name_line"]), net])
            else:
                lines.append([f"/{sub}", clean(name), net])
        blocks.append((int(main), lines))
    blocks.sort(key=lambda b: b[0])
    return [line for _, lines in blocks for line in lines]


def write_csv(path, year_end, lines):
    with open(path, "w", newline="", encoding="utf-8") as f:
        writer = csv.writer(f)
        writer.writerow(["Account", "Description", f"Year End {year_end:%d/%m/%Y}"])
        writer.writerows(lines)


def main(argv=None):
    p = argparse.ArgumentParser(description="QuickBooks trial balance to IRIS import CSV")
    p.add_argument("tb", help="QuickBooks trial balance, .xlsx or .csv")
    p.add_argument("--codes", action="append", default=[], metavar="FILE",
                   help="extra codes file, on top of the starter list (repeatable)")
    p.add_argument("--no-starter", action="store_true", help="ignore the starter list")
    p.add_argument("--out", help="output file (default: [Company] IRIS TB YE [date].csv)")
    p.add_argument("--year-end", help="DD/MM/YYYY, if it isn't on the trial balance")
    p.add_argument("--keep-zero", action="store_true", help="keep accounts with no balance")
    args = p.parse_args(argv)
    try:
        company, year_end, accounts = parse_tb(args.tb)
        if args.year_end:
            year_end = parse_date(args.year_end)
        if not year_end:
            raise TBError("Can't read the year end. Pass it with --year-end DD/MM/YYYY")
        codes = load_codes(([] if args.no_starter else [DEFAULT_CODES]) + args.codes)
        lines = build(accounts, codes, args.keep_zero)
        out = args.out or f"{clean(company or 'Client')} IRIS TB YE {year_end:%d%b%y}.csv"
        write_csv(out, year_end, lines)
    except (TBError, OSError) as e:
        print(f"Stopped. {e}", file=sys.stderr)
        return 1
    print(f"{company}, year end {year_end:%d %b %Y}")
    print(f"{len(accounts)} accounts read, {len(lines)} lines written. Debits and credits agree.")
    print(f"Saved: {out}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
