"""
Order reconciliation: follow every PO from order -> label/tracking -> tracking submitted -> invoiced,
and list the ones that got stuck.

Read-only. It never opens a browser and never submits anything. It reads the files the
automation already writes to the Cornerstone share:

  * Ordered    order CSVs (6-CSV Order Files, Order Splitter "CSV File Output")
  * Labeled    Lowe's Fedex Master.xlsx and WorldShip UPS_CSV_EXPORT.csv (PO + tracking)
  * Submitted  tracking_submitted events from run history (Lowe's today; more retailers later)
  * Invoiced   "<Retailer> Invoice Report M-D-YYYY.xlsx" files

Because the carrier files are overwritten every day, every run copies what it finds into a
ledger table in the run-history database. Evidence builds up over time, so the report gets
more complete the longer it runs.

Output: "Reconciliation M-D-YYYY.xlsx" in output_dir (see reconcile_config.json) with
Exceptions, Summary, All Orders, Recent Runs and Sources sheets.

    python reconcile.py               # normal run
    python reconcile.py --inspect     # show which files and PO columns were detected, write nothing
    python reconcile.py --date 2026-12-18
"""

from __future__ import annotations

import argparse
import csv
import glob
import json
import os
import re
import sys
from collections import defaultdict
from contextlib import closing
from dataclasses import dataclass, field
from datetime import date, datetime, timedelta
from pathlib import Path

HERE = Path(__file__).resolve().parent
ROOT = HERE.parent
INVENTORY_DIR = ROOT / "Inventory Submissions"
if str(INVENTORY_DIR) not in sys.path:
    sys.path.insert(0, str(INVENTORY_DIR))

from automation import run_history  # noqa: E402

DEFAULT_CONFIG = HERE / "reconcile_config.json"
DATE_IN_NAME = re.compile(r"(?<!\d)(\d{1,2})-(\d{1,2})-(\d{4})(?!\d)")
PO_DIGITS_MIN = 5

STATUS_INVOICED = "Invoiced"
STATUS_SUBMITTED = "Tracking submitted"
STATUS_LABELED = "Labeled"
STATUS_ORDERED = "Awaiting label"


def _log(msg: str) -> None:
    print(f"[reconcile] {msg}", flush=True)


# ------------------------------------------------------------------ helpers


def normalize_po(raw: object) -> str:
    """Longest digit run of 5+ (same rule as the Lowe's tracker); else the trimmed text."""
    text = str(raw if raw is not None else "").strip()
    if text.endswith(".0") and text[:-2].isdigit():  # Excel numbers
        text = text[:-2]
    runs = re.findall(rf"\d{{{PO_DIGITS_MIN},}}", text)
    if runs:
        return max(runs, key=len)
    return text.split()[0].upper() if text.split() else ""


def normalize_tracking(raw: object) -> str:
    text = str(raw if raw is not None else "").strip().upper()
    return text.split()[0] if text.split() else ""


def date_from_name(name: str) -> date | None:
    m = DATE_IN_NAME.search(name)
    if not m:
        return None
    try:
        return date(int(m.group(3)), int(m.group(1)), int(m.group(2)))
    except ValueError:
        return None


def stamp(d: date) -> str:
    return f"{d.month}-{d.day}-{d.year}"


def business_days_between(start: date, end: date) -> int:
    """Weekdays after start up to and including end (0 if same day)."""
    if end <= start:
        return 0
    days = 0
    cur = start
    while cur < end:
        cur += timedelta(days=1)
        if cur.weekday() < 5:
            days += 1
    return days


def col_letter_to_index(letter: str) -> int:
    n = 0
    for ch in letter.strip().upper():
        n = n * 26 + (ord(ch) - ord("A") + 1)
    return n - 1


def _norm_header(h: object) -> str:
    return re.sub(r"[^a-z0-9#]", "", str(h or "").lower())


def _expand(pattern: str, roots: dict[str, str]) -> str:
    out = pattern
    for key, val in roots.items():
        out = out.replace("{" + key + "}", val)
    if os.sep == "/":  # testing on Linux/macOS
        out = out.replace("\\", "/")
    return out


def read_table(path: Path) -> list[list[str]]:
    """Rows of strings from .csv / .xlsx / .xlsm (first sheet)."""
    suffix = path.suffix.lower()
    if suffix in (".xlsx", ".xlsm"):
        from openpyxl import load_workbook

        wb = load_workbook(path, read_only=True, data_only=True)
        try:
            ws = wb.worksheets[0]
            return [["" if v is None else str(v) for v in row] for row in ws.iter_rows(values_only=True)]
        finally:
            wb.close()
    for enc in ("utf-8-sig", "cp1252", "latin-1"):
        try:
            with path.open("r", newline="", encoding=enc) as fh:
                sample = fh.read(4096)
                fh.seek(0)
                try:
                    dialect = csv.Sniffer().sniff(sample, delimiters=",\t;|")
                except csv.Error:
                    dialect = csv.excel
                return [list(r) for r in csv.reader(fh, dialect)]
        except UnicodeDecodeError:
            continue
    return []


def find_po_column(rows: list[list[str]], hints: list[str], override: str = "") -> tuple[int, int, str]:
    """
    Return (header_row_index, column_index, how) for the PO column.
    header_row_index is -1 when the file has no header (column forced by letter).
    """
    override = (override or "").strip()
    if override:
        want = _norm_header(override)
        for r_i, row in enumerate(rows[:20]):
            norms = [_norm_header(c) for c in row]
            if want in norms:
                return r_i, norms.index(want), f"header {override!r} (config)"
        if re.fullmatch(r"[A-Z]{1,2}", override):  # a column letter, file has no such header
            return -1, col_letter_to_index(override), f"column {override} (config)"
        return -1, -1, f"configured column {override!r} not found"

    hint_norms = [_norm_header(h) for h in hints]
    for r_i, row in enumerate(rows[:20]):
        norms = [_norm_header(c) for c in row]
        for hint in hint_norms:  # exact header match, in hint order
            if hint in norms:
                return r_i, norms.index(hint), f"header {row[norms.index(hint)]!r}"
        for c_i, n in enumerate(norms):  # looser: contains "po", not a date/line/qty column
            if (n.startswith("po") or "purchaseorder" in n) and not any(
                x in n for x in ("date", "line", "qty", "type", "status", "box", "position")
            ):
                return r_i, c_i, f"header {row[c_i]!r} (guessed)"
    return -1, -1, "PO column not found"


# ------------------------------------------------------------------ collection


@dataclass
class SourceNote:
    stage: str
    retailer: str
    path: str
    rows: int = 0
    pos: int = 0
    how: str = ""
    problem: str = ""


@dataclass
class Collected:
    orders: dict[tuple[str, str], tuple[date, str]] = field(default_factory=dict)
    tracking: list[tuple[str, str, str, str]] = field(default_factory=list)  # retailer, po, tracking, source
    invoices: dict[tuple[str, str], tuple[date, str]] = field(default_factory=dict)
    notes: list[SourceNote] = field(default_factory=list)


def _files_in_window(patterns: list[str], roots: dict[str, str], since: date, until: date) -> list[tuple[Path, date]]:
    out: dict[str, tuple[Path, date]] = {}
    for pat in patterns:
        for name in glob.glob(_expand(pat, roots)):
            p = Path(name)
            d = date_from_name(p.name)
            if d is None or not (since <= d <= until):
                continue
            out[str(p).lower()] = (p, d)
    return sorted(out.values(), key=lambda t: t[1])


def collect(cfg: dict, report_day: date) -> Collected:
    col = Collected()
    roots = cfg.get("roots", {})
    hints = cfg.get("po_header_hints") or ["PO"]
    lookback = int(cfg.get("lookback_days", 21))
    since = report_day - timedelta(days=lookback + 7)

    for key, rcfg in (cfg.get("retailers") or {}).items():
        # ---- orders
        for path, d in _files_in_window(rcfg.get("order_globs") or [], roots, since, report_day):
            note = SourceNote("Ordered", key, str(path))
            col.notes.append(note)
            try:
                rows = read_table(path)
            except Exception as exc:
                note.problem = f"could not read: {exc}"
                continue
            hdr, ci, note.how = find_po_column(rows, hints, rcfg.get("order_po_column", ""))
            if ci < 0:
                note.problem = note.how
                continue
            found: set[str] = set()
            for row in rows[hdr + 1:]:
                if ci < len(row):
                    po = normalize_po(row[ci])
                    if po and re.search(r"\d", po):
                        found.add(po)
            note.rows, note.pos = max(0, len(rows) - hdr - 1), len(found)
            for po in found:
                prev = col.orders.get((key, po))
                if prev is None or d < prev[0]:
                    col.orders[(key, po)] = (d, path.name)

        # ---- invoices
        for path, d in _files_in_window(rcfg.get("invoice_globs") or [], roots, since, report_day):
            note = SourceNote("Invoiced", key, str(path))
            col.notes.append(note)
            try:
                rows = read_table(path)
            except Exception as exc:
                note.problem = f"could not read: {exc}"
                continue
            inv_hints = hints + (["Invoice Number"] if key == "tractor" else [])
            hdr, ci, note.how = find_po_column(rows, inv_hints, rcfg.get("invoice_po_column", ""))
            if ci < 0:
                note.problem = note.how
                continue
            found = set()
            for row in rows[hdr + 1:]:
                if ci < len(row):
                    po = normalize_po(row[ci])
                    if po and re.search(r"\d", po):
                        found.add(po)
            note.rows, note.pos = max(0, len(rows) - hdr - 1), len(found)
            for po in found:
                prev = col.invoices.get((key, po))
                if prev is None or d < prev[0]:
                    col.invoices[(key, po)] = (d, path.name)

    # ---- carrier files (PO + tracking)
    for ccfg in cfg.get("carrier_files") or []:
        path = Path(_expand(ccfg.get("path", ""), {}))
        retailer = (ccfg.get("retailer") or "").strip()
        note = SourceNote("Labeled", retailer or "(any)", str(path))
        col.notes.append(note)
        if not path.is_file():
            note.problem = "file not found"
            continue
        try:
            rows = read_table(path)
        except Exception as exc:
            note.problem = f"could not read: {exc}"
            continue
        po_i = col_letter_to_index(ccfg.get("po_column", "A"))
        tr_i = col_letter_to_index(ccfg.get("tracking_column", "B"))
        start = max(0, int(ccfg.get("first_data_row", 1)) - 1)
        note.how = f"PO col {ccfg.get('po_column')}, tracking col {ccfg.get('tracking_column')}"
        n = 0
        for row in rows[start:]:
            if max(po_i, tr_i) >= len(row):
                continue
            po, trk = normalize_po(row[po_i]), normalize_tracking(row[tr_i])
            if not po or not trk or not re.search(r"\d", po) or len(trk) < 8:
                continue  # header or blank row
            col.tracking.append((retailer, po, trk, ccfg.get("name") or path.name))
            n += 1
        note.rows, note.pos = max(0, len(rows) - start), n
    return col


# ------------------------------------------------------------------ ledger

_LEDGER = """
CREATE TABLE IF NOT EXISTS recon_po (
    retailer        TEXT NOT NULL,
    po              TEXT NOT NULL,
    order_date      TEXT,
    order_file      TEXT,
    tracking        TEXT,
    tracking_source TEXT,
    labeled_seen    TEXT,
    submitted_at    TEXT,
    invoice_date    TEXT,
    invoice_file    TEXT,
    first_seen      TEXT,
    last_seen       TEXT,
    PRIMARY KEY (retailer, po)
);
CREATE TABLE IF NOT EXISTS recon_tracking (
    tracking   TEXT NOT NULL,
    retailer   TEXT NOT NULL,
    po         TEXT NOT NULL,
    source     TEXT,
    first_seen TEXT,
    PRIMARY KEY (tracking, retailer, po)
);
"""


def _local_day(ts: str) -> str:
    try:
        return datetime.fromisoformat(ts).astimezone().date().isoformat()
    except (TypeError, ValueError):
        return (ts or "")[:10]


def update_ledger(conn, col: Collected, today: str) -> None:
    conn.executescript(_LEDGER)

    def ensure(retailer: str, po: str) -> None:
        conn.execute(
            "INSERT OR IGNORE INTO recon_po (retailer, po, first_seen, last_seen) VALUES (?,?,?,?)",
            (retailer, po, today, today),
        )
        conn.execute("UPDATE recon_po SET last_seen=? WHERE retailer=? AND po=?", (today, retailer, po))

    for (r, po), (d, f) in col.orders.items():
        ensure(r, po)
        conn.execute(
            "UPDATE recon_po SET order_date=?, order_file=? WHERE retailer=? AND po=? "
            "AND (order_date IS NULL OR order_date > ?)",
            (d.isoformat(), f, r, po, d.isoformat()),
        )

    for r, po, trk, src in col.tracking:
        if not r:  # UPS export has no retailer column: find the PO's retailer
            hit = conn.execute(
                "SELECT retailer FROM recon_po WHERE po=? AND retailer!='' ORDER BY order_date DESC LIMIT 1",
                (po,),
            ).fetchone()
            r = hit[0] if hit else ""
        ensure(r, po)
        conn.execute(
            "UPDATE recon_po SET tracking=?, tracking_source=?, labeled_seen=COALESCE(labeled_seen, ?) "
            "WHERE retailer=? AND po=?",
            (trk, src, today, r, po),
        )
        conn.execute(
            "INSERT OR IGNORE INTO recon_tracking (tracking, retailer, po, source, first_seen) VALUES (?,?,?,?,?)",
            (trk, r, po, src, today),
        )

    for (r, po), (d, f) in col.invoices.items():
        ensure(r, po)
        conn.execute(
            "UPDATE recon_po SET invoice_date=?, invoice_file=? WHERE retailer=? AND po=? "
            "AND (invoice_date IS NULL OR invoice_date > ?)",
            (d.isoformat(), f, r, po, d.isoformat()),
        )

    # Tracking submitted (from run history po_events).
    for row in conn.execute(
        "SELECT retailer, po, MIN(ts) ts, MAX(tracking) trk FROM po_events "
        "WHERE stage='tracking_submitted' GROUP BY retailer, po"
    ).fetchall():
        r, po = row["retailer"] or "", normalize_po(row["po"])
        ensure(r, po)
        conn.execute(
            "UPDATE recon_po SET submitted_at=COALESCE(submitted_at, ?), tracking=COALESCE(tracking, ?) "
            "WHERE retailer=? AND po=?",
            (_local_day(row["ts"]), normalize_tracking(row["trk"]) or None, r, po),
        )

    # Tracking seen before its order file: move it onto the real retailer row.
    for row in conn.execute(
        "SELECT u.po, u.tracking, u.tracking_source, u.labeled_seen, k.retailer FROM recon_po u "
        "JOIN recon_po k ON k.po=u.po AND k.retailer!='' WHERE u.retailer=''"
    ).fetchall():
        conn.execute(
            "UPDATE recon_po SET tracking=COALESCE(tracking, ?), tracking_source=COALESCE(tracking_source, ?), "
            "labeled_seen=COALESCE(labeled_seen, ?) WHERE retailer=? AND po=?",
            (row["tracking"], row["tracking_source"], row["labeled_seen"], row["retailer"], row["po"]),
        )
        conn.execute("UPDATE recon_tracking SET retailer=? WHERE retailer='' AND po=?", (row["retailer"], row["po"]))
        conn.execute("DELETE FROM recon_po WHERE retailer='' AND po=?", (row["po"],))


# ------------------------------------------------------------------ analysis


@dataclass
class Row:
    retailer: str
    po: str
    order_date: date | None
    status: str
    tracking: str
    tracking_source: str
    submitted_at: str
    invoice_date: str
    invoice_file: str
    order_file: str
    age_bd: int | None
    problem: str = ""
    severity: str = ""


def _d(s: str | None) -> date | None:
    try:
        return date.fromisoformat(s) if s else None
    except ValueError:
        return None


def analyse(conn, cfg: dict, report_day: date) -> tuple[list[Row], list[Row]]:
    lookback = int(cfg.get("lookback_days", 21))
    label_grace = int(cfg.get("label_grace_business_days", 1))
    invoice_grace = int(cfg.get("invoice_grace_business_days", 3))
    since = report_day - timedelta(days=lookback)
    labels = {k: v.get("label", k) for k, v in (cfg.get("retailers") or {}).items()}

    dup_tracking = defaultdict(set)
    for r in conn.execute("SELECT tracking, retailer, po FROM recon_tracking"):
        dup_tracking[r["tracking"]].add((r["retailer"], r["po"]))

    all_rows: list[Row] = []
    exceptions: list[Row] = []
    for r in conn.execute("SELECT * FROM recon_po ORDER BY order_date, retailer, po"):
        od = _d(r["order_date"])
        inv = _d(r["invoice_date"])
        anchor = od or _d(r["labeled_seen"]) or _d(r["first_seen"])
        if anchor and anchor < since:
            continue  # outside the window
        if inv:
            status = STATUS_INVOICED
        elif r["submitted_at"]:
            status = STATUS_SUBMITTED
        elif r["tracking"]:
            status = STATUS_LABELED
        else:
            status = STATUS_ORDERED
        age = business_days_between(od, report_day) if od else None
        row = Row(
            retailer=labels.get(r["retailer"], r["retailer"] or "Unknown retailer"),
            po=r["po"],
            order_date=od,
            status=status,
            tracking=r["tracking"] or "",
            tracking_source=r["tracking_source"] or "",
            submitted_at=r["submitted_at"] or "",
            invoice_date=r["invoice_date"] or "",
            invoice_file=r["invoice_file"] or "",
            order_file=r["order_file"] or "",
            age_bd=age,
        )
        all_rows.append(row)

        problems: list[tuple[str, str]] = []
        if od and status == STATUS_ORDERED and age is not None and age > label_grace:
            problems.append(("High", f"No tracking {age} business day(s) after order"))
        if od and status in (STATUS_LABELED, STATUS_SUBMITTED) and age is not None and age > invoice_grace:
            problems.append(("Medium", f"Shipped but not invoiced after {age} business day(s)"))
        if not od and status != STATUS_INVOICED and r["tracking"]:
            problems.append(("Low", "Tracking found but PO is not in any order file read"))
        if r["tracking"] and len(dup_tracking.get(r["tracking"], ())) > 1:
            others = sorted(p for _, p in dup_tracking[r["tracking"]] if p != r["po"])
            problems.append(("Medium", f"Tracking also used on PO {', '.join(others)}"))
        if problems:
            sev_rank = {"High": 0, "Medium": 1, "Low": 2}
            problems.sort(key=lambda t: sev_rank[t[0]])
            row.severity = problems[0][0]
            row.problem = "; ".join(p for _, p in problems)
            exceptions.append(row)

    sev_rank = {"High": 0, "Medium": 1, "Low": 2}
    exceptions.sort(key=lambda x: (sev_rank.get(x.severity, 9), x.order_date or date.min, x.retailer))
    return all_rows, exceptions


# ------------------------------------------------------------------ output


def recent_runs(conn, limit: int = 30) -> list[dict]:
    out = []
    for r in conn.execute("SELECT * FROM runs ORDER BY started_at DESC LIMIT ?", (limit,)).fetchall():
        failed = [
            s["name"] for s in conn.execute("SELECT name FROM steps WHERE run_id=? AND ok=0", (r["id"],))
        ]
        errs = [
            f"{e['step']}: {e['detail']}"
            for e in conn.execute("SELECT step, detail FROM events WHERE run_id=? AND kind='error' LIMIT 5", (r["id"],))
        ]
        out.append({**dict(r), "failed_steps": "; ".join(failed), "errors": " | ".join(errs)})
    return out


def write_workbook(path: Path, report_day: date, all_rows: list[Row], exceptions: list[Row],
                   notes: list[SourceNote], runs: list[dict]) -> None:
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    head_font = Font(bold=True, color="FFFFFF")
    head_fill = PatternFill("solid", fgColor="305496")
    sev_fill = {
        "High": PatternFill("solid", fgColor="F8CBAD"),
        "Medium": PatternFill("solid", fgColor="FFE699"),
        "Low": PatternFill("solid", fgColor="DDEBF7"),
    }

    def sheet(ws, headers: list[str], rows: list[list], widths: list[int]) -> None:
        ws.append(headers)
        for c in ws[1]:
            c.font, c.fill = head_font, head_fill
            c.alignment = Alignment(vertical="center")
        for r in rows:
            ws.append(r)
        for i, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(i)].width = w
        ws.freeze_panes = "A2"
        if rows:
            ws.auto_filter.ref = ws.dimensions

    wb = Workbook()
    ws = wb.active
    ws.title = "Exceptions"
    sheet(
        ws,
        ["Severity", "Retailer", "PO", "Order date", "Bus. days", "Status", "Problem", "Tracking", "Order file"],
        [[e.severity, e.retailer, e.po, e.order_date, e.age_bd, e.status, e.problem, e.tracking, e.order_file]
         for e in exceptions],
        [10, 20, 16, 12, 9, 18, 60, 24, 36],
    )
    for row in ws.iter_rows(min_row=2):
        fill = sev_fill.get(row[0].value)
        if fill:
            for c in row:
                c.fill = fill
    for c in ws["D"][1:]:
        c.number_format = "m/d/yyyy"

    # Summary
    ws = wb.create_sheet("Summary")
    statuses = [STATUS_ORDERED, STATUS_LABELED, STATUS_SUBMITTED, STATUS_INVOICED]
    counts: dict[str, dict[str, int]] = defaultdict(lambda: defaultdict(int))
    exc_counts: dict[str, int] = defaultdict(int)
    for r in all_rows:
        counts[r.retailer][r.status] += 1
    for e in exceptions:
        exc_counts[e.retailer] += 1
    rows = []
    for retailer in sorted(counts):
        c = counts[retailer]
        rows.append([retailer, *[c.get(s, 0) for s in statuses], sum(c.values()), exc_counts.get(retailer, 0)])
    rows.append(["Total", *[sum(counts[r].get(s, 0) for r in counts) for s in statuses],
                 len(all_rows), len(exceptions)])
    sheet(ws, ["Retailer", *statuses, "Total POs", "Exceptions"], rows, [22, 15, 12, 18, 12, 11, 11])
    for c in ws[ws.max_row]:
        c.font = Font(bold=True)
    ws.append([])
    ws.append([f"Report day {stamp(report_day)} — generated {datetime.now():%m/%d/%Y %I:%M %p}"])

    ws = wb.create_sheet("All Orders")
    sheet(
        ws,
        ["Retailer", "PO", "Order date", "Status", "Tracking", "Tracking from", "Tracking submitted",
         "Invoice date", "Invoice file", "Order file"],
        [[r.retailer, r.po, r.order_date, r.status, r.tracking, r.tracking_source,
          _d(r.submitted_at), _d(r.invoice_date), r.invoice_file, r.order_file] for r in all_rows],
        [20, 16, 12, 18, 24, 22, 16, 12, 36, 36],
    )
    for letter in ("C", "G", "H"):
        for c in ws[letter][1:]:
            c.number_format = "m/d/yyyy"

    ws = wb.create_sheet("Recent Runs")
    sheet(
        ws,
        ["Started", "Status", "Errors", "Skips", "Warnings", "Source", "Failed steps", "First errors", "Run id"],
        [[run_history._local(r["started_at"]), r["status"], r["error_count"], r["skip_count"], r["warn_count"],
          f"{r['source'] or ''} {r['args'] or ''}".strip(), r["failed_steps"], r["errors"], r["id"]]
         for r in runs],
        [17, 10, 7, 7, 9, 40, 40, 80, 24],
    )

    ws = wb.create_sheet("Sources")
    sheet(
        ws,
        ["Stage", "Retailer", "File", "Rows", "POs", "PO column", "Problem"],
        [[n.stage, n.retailer, n.path, n.rows, n.pos, n.how, n.problem] for n in notes],
        [10, 12, 90, 7, 7, 34, 30],
    )

    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)


def resolve_output_dir(cfg: dict) -> Path:
    primary = Path(_expand(cfg.get("output_dir") or "", {})) if cfg.get("output_dir") else None
    if primary:
        try:
            primary.mkdir(parents=True, exist_ok=True)
            return primary
        except OSError as exc:
            _log(f"Output folder not reachable ({primary}): {exc}")
    fb = Path(cfg.get("output_dir_fallback") or "output")
    if not fb.is_absolute():
        fb = HERE / fb
    _log(f"Saving to fallback folder instead: {fb}")
    return fb


# ------------------------------------------------------------------ main


def main(argv: list[str] | None = None) -> int:
    p = argparse.ArgumentParser(description="Reconcile orders -> tracking -> invoices and list stuck POs.")
    p.add_argument("--config", type=Path, default=DEFAULT_CONFIG)
    p.add_argument("--date", help="Report day YYYY-MM-DD (default today)")
    p.add_argument("--inspect", action="store_true",
                   help="Only show which files and PO columns were found. Writes nothing.")
    p.add_argument("--out", type=Path, help="Write the workbook here instead of output_dir.")
    a = p.parse_args(argv)

    cfg = json.loads(a.config.read_text(encoding="utf-8"))
    report_day = date.fromisoformat(a.date) if a.date else date.today()

    col = collect(cfg, report_day)

    if a.inspect:
        print(f"\nFiles read for report day {stamp(report_day)}:\n")
        for n in col.notes:
            flag = f"  <-- {n.problem}" if n.problem else ""
            print(f"  {n.stage:9} {n.retailer:9} POs={n.pos:<5} rows={n.rows:<6} {n.how}{flag}")
            print(f"            {n.path}")
        if not col.notes:
            print("  (no files matched — check roots / globs in reconcile_config.json)")
        print(f"\nOrders: {len(col.orders)}  Tracking rows: {len(col.tracking)}  Invoiced POs: {len(col.invoices)}")
        return 0

    run_history.start_run("reconcile", list(argv if argv is not None else sys.argv[1:]))
    with closing(run_history.connect()) as conn:
        with conn:
            update_ledger(conn, col, report_day.isoformat())
        all_rows, exceptions = analyse(conn, cfg, report_day)
    high = sum(1 for e in exceptions if e.severity == "High")
    if high:
        run_history.record_event("warn", "Reconciliation", f"{high} PO(s) with no tracking past grace period")
    run_history.finish_run(success=True)
    with closing(run_history.connect()) as conn:
        runs = recent_runs(conn)

    out = a.out or (resolve_output_dir(cfg) / f"Reconciliation {stamp(report_day)}.xlsx")
    try:
        write_workbook(out, report_day, all_rows, exceptions, col.notes, runs)
    except PermissionError:
        out = out.with_name(out.stem + f" ({datetime.now():%H%M}).xlsx")  # open in Excel
        write_workbook(out, report_day, all_rows, exceptions, col.notes, runs)

    by_sev = defaultdict(int)
    for e in exceptions:
        by_sev[e.severity] += 1
    problems = [n for n in col.notes if n.problem]
    _log(f"POs in window: {len(all_rows)}   Exceptions: {len(exceptions)} "
         f"(High {by_sev['High']}, Medium {by_sev['Medium']}, Low {by_sev['Low']})")
    for e in exceptions[:15]:
        _log(f"  {e.severity:6} {e.retailer:20} PO {e.po:14} {e.problem}")
    if len(exceptions) > 15:
        _log(f"  ... {len(exceptions) - 15} more in the workbook")
    for n in problems:
        _log(f"  Source problem: {n.stage} {n.retailer}: {n.problem} — {n.path}")
    _log(f"Saved {out}")

    return 0


if __name__ == "__main__":
    sys.exit(main())
