"""
Permanent run history for the automation workflows (SQLite).

Every run of run_full_workflow.py / run_scheduled_workflow.py gets a row in ``runs``.
Each subprocess step, every skip / error / warning, and per-PO events (e.g. tracking
submitted) are kept so you can look back over weeks of runs.

Database location
-----------------
``AUTOMATION_HISTORY_DB`` in the environment (or .env) wins. Otherwise:
``%LOCALAPPDATA%\\Cornerstone Automation\\history.db`` on Windows,
``~/.cornerstone-automation/history.db`` elsewhere.

Keep the file on a LOCAL disk. SQLite files synced by OneDrive or opened over a network
share can corrupt. If two PCs need one shared history, point both at a share only after
reading the note in Reconciliation/README.md.

Child processes find the current run through ``WORKFLOW_RUN_ID`` (inherited env var).

Nothing here may break the automation: every public function swallows its own errors.

CLI
---
    python -m automation.run_history                 # last 15 runs
    python -m automation.run_history --show <run_id> # steps + events of one run
    python -m automation.run_history --stats 30      # failure rate per step, last 30 days
    python -m automation.run_history --where         # print the database path
"""

from __future__ import annotations

import argparse
import os
import socket
import sqlite3
import sys
import time
import uuid
from contextlib import closing
from datetime import datetime, timedelta, timezone
from pathlib import Path
from typing import Any, Iterable

RUN_ID_ENV = "WORKFLOW_RUN_ID"
RUN_OWNER_ENV = "WORKFLOW_RUN_OWNER_PID"
DB_ENV = "AUTOMATION_HISTORY_DB"
DISABLE_ENV = "AUTOMATION_HISTORY_DISABLED"

_SCHEMA = """
CREATE TABLE IF NOT EXISTS runs (
    id           TEXT PRIMARY KEY,
    started_at   TEXT NOT NULL,
    finished_at  TEXT,
    source       TEXT,
    args         TEXT,
    host         TEXT,
    status       TEXT,          -- running | success | failed
    error_count  INTEGER DEFAULT 0,
    skip_count   INTEGER DEFAULT 0,
    warn_count   INTEGER DEFAULT 0
);
CREATE TABLE IF NOT EXISTS steps (
    id           INTEGER PRIMARY KEY AUTOINCREMENT,
    run_id       TEXT,
    name         TEXT NOT NULL,
    started_at   TEXT NOT NULL,
    finished_at  TEXT,
    duration_s   REAL,
    ok           INTEGER,
    detail       TEXT
);
CREATE TABLE IF NOT EXISTS events (
    id           INTEGER PRIMARY KEY AUTOINCREMENT,
    run_id       TEXT,
    ts           TEXT NOT NULL,
    kind         TEXT NOT NULL, -- skip | error | warn
    step         TEXT,
    detail       TEXT
);
CREATE TABLE IF NOT EXISTS po_events (
    id           INTEGER PRIMARY KEY AUTOINCREMENT,
    run_id       TEXT,
    ts           TEXT NOT NULL,
    retailer     TEXT,
    po           TEXT NOT NULL,
    stage        TEXT NOT NULL, -- e.g. tracking_submitted, invoice_submitted
    tracking     TEXT,
    detail       TEXT,
    source       TEXT
);
CREATE INDEX IF NOT EXISTS ix_steps_run ON steps(run_id);
CREATE INDEX IF NOT EXISTS ix_events_run ON events(run_id);
CREATE INDEX IF NOT EXISTS ix_po_events_po ON po_events(retailer, po);
CREATE INDEX IF NOT EXISTS ix_runs_started ON runs(started_at);
"""


def _now() -> str:
    return datetime.now(timezone.utc).isoformat(timespec="seconds")


_WARNED = False


def _warn(msg: str) -> None:
    """Print one warning per process; history problems must never flood the run log."""
    global _WARNED
    if _WARNED:
        return
    _WARNED = True
    try:
        print(f"[run-history] {msg} — run continues without history.", file=sys.stderr, flush=True)
    except Exception:
        pass


def _load_dotenv_db_setting() -> None:
    """Pick up AUTOMATION_HISTORY_DB from Inventory Submissions/.env if not already set."""
    if os.environ.get(DB_ENV):
        return
    env_file = Path(__file__).resolve().parent.parent / ".env"
    if not env_file.is_file():
        return
    try:
        for line in env_file.read_text(encoding="utf-8", errors="ignore").splitlines():
            line = line.strip()
            if line.startswith(f"{DB_ENV}=") or line.startswith(f"{DISABLE_ENV}="):
                key, _, value = line.partition("=")
                os.environ.setdefault(key.strip(), value.strip().strip('"').strip("'"))
    except OSError:
        pass


def db_path() -> Path:
    _load_dotenv_db_setting()
    raw = (os.environ.get(DB_ENV) or "").strip()
    if raw:
        return Path(raw).expanduser()
    local = os.environ.get("LOCALAPPDATA")
    if local:
        return Path(local) / "Cornerstone Automation" / "history.db"
    return Path.home() / ".cornerstone-automation" / "history.db"


def _disabled() -> bool:
    _load_dotenv_db_setting()
    return (os.environ.get(DISABLE_ENV) or "").strip().lower() in ("1", "true", "yes")


def connect() -> sqlite3.Connection:
    """Open the history DB (creates it and the tables on first use)."""
    path = db_path()
    path.parent.mkdir(parents=True, exist_ok=True)
    conn = sqlite3.connect(str(path), timeout=15)
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA busy_timeout = 15000")
    try:
        conn.execute("PRAGMA journal_mode = WAL")  # parallel lanes write at the same time
    except sqlite3.DatabaseError:
        pass
    conn.executescript(_SCHEMA)
    return conn


def _write(sql: str, params: Iterable[Any]) -> int | None:
    if _disabled():
        return None
    for attempt in range(3):
        try:
            with closing(connect()) as conn:
                with conn:
                    cur = conn.execute(sql, tuple(params))
                    return cur.lastrowid
        except sqlite3.OperationalError as exc:  # locked — retry briefly
            if attempt == 2:
                _warn(f"could not write history ({exc})")
            time.sleep(0.5 * (attempt + 1))
        except Exception as exc:  # never break the automation
            _warn(f"could not write history ({exc})")
            return None
    return None


def current_run_id() -> str | None:
    return (os.environ.get(RUN_ID_ENV) or "").strip() or None


# ---------------------------------------------------------------- runs


def start_run(source: str, args: list[str] | None = None) -> str | None:
    """
    Start a run unless one is already active (child of a scheduled run).

    Returns the run id. The process that creates the run "owns" it and is the
    only one that should call finish_run.
    """
    existing = current_run_id()
    if existing:
        return existing
    run_id = datetime.now().strftime("%Y%m%d-%H%M%S-") + uuid.uuid4().hex[:6]
    os.environ[RUN_ID_ENV] = run_id
    os.environ[RUN_OWNER_ENV] = str(os.getpid())
    _write(
        "INSERT INTO runs (id, started_at, source, args, host, status) VALUES (?,?,?,?,?,?)",
        (run_id, _now(), source, " ".join(args or []), socket.gethostname(), "running"),
    )
    return run_id


def owns_current_run() -> bool:
    return (os.environ.get(RUN_OWNER_ENV) or "") == str(os.getpid())


def finish_run(*, success: bool, extra_errors: list[str] | None = None) -> None:
    """Close the run (only if this process started it)."""
    run_id = current_run_id()
    if not run_id or not owns_current_run():
        return
    for msg in extra_errors or []:
        msg = (msg or "").strip()
        if msg:
            record_event("error", "Workflow", msg, dedupe=True)
    if _disabled():
        return
    try:
        with closing(connect()) as conn:
            with conn:
                counts = {
                    row["kind"]: row["n"]
                    for row in conn.execute(
                        "SELECT kind, COUNT(*) n FROM events WHERE run_id=? GROUP BY kind", (run_id,)
                    )
                }
                failed_steps = conn.execute(
                    "SELECT COUNT(*) FROM steps WHERE run_id=? AND ok=0", (run_id,)
                ).fetchone()[0]
                errors = counts.get("error", 0)
                status = "success" if success and errors == 0 and failed_steps == 0 else "failed"
                conn.execute(
                    "UPDATE runs SET finished_at=?, status=?, error_count=?, skip_count=?, warn_count=? "
                    "WHERE id=?",
                    (_now(), status, errors, counts.get("skip", 0), counts.get("warn", 0), run_id),
                )
    except Exception as exc:
        _warn(f"could not close run ({exc})")


# ---------------------------------------------------------------- steps


def step_started(name: str) -> int | None:
    return _write(
        "INSERT INTO steps (run_id, name, started_at) VALUES (?,?,?)",
        (current_run_id(), name, _now()),
    )


def step_finished(step_id: int | None, *, ok: bool, detail: str = "", duration_s: float | None = None) -> None:
    if step_id is None:
        return
    _write(
        "UPDATE steps SET finished_at=?, ok=?, detail=?, duration_s=? WHERE id=?",
        (_now(), 1 if ok else 0, detail or "", duration_s, step_id),
    )


# ---------------------------------------------------------------- events


def record_event(kind: str, step: str, detail: str, *, dedupe: bool = False) -> None:
    run_id = current_run_id()
    if dedupe and not _disabled():
        try:
            with closing(connect()) as conn:
                hit = conn.execute(
                    "SELECT 1 FROM events WHERE run_id IS ? AND kind=? AND (detail=? OR step || ': ' || detail=?)",
                    (run_id, kind, detail, detail),
                ).fetchone()
                if hit:
                    return
        except Exception:
            pass
    _write(
        "INSERT INTO events (run_id, ts, kind, step, detail) VALUES (?,?,?,?,?)",
        (run_id, _now(), kind, step, detail),
    )


def record_po_event(
    stage: str,
    po: str,
    *,
    retailer: str = "",
    tracking: str = "",
    detail: str = "",
    source: str = "",
) -> None:
    """Record something that happened to one PO (used by Reconciliation)."""
    po = (po or "").strip()
    if not po:
        return
    _write(
        "INSERT INTO po_events (run_id, ts, retailer, po, stage, tracking, detail, source) "
        "VALUES (?,?,?,?,?,?,?,?)",
        (current_run_id(), _now(), retailer, po, stage, tracking or "", detail or "", source or ""),
    )


# ---------------------------------------------------------------- CLI


def _local(ts: str | None) -> str:
    if not ts:
        return ""
    try:
        return datetime.fromisoformat(ts).astimezone().strftime("%Y-%m-%d %H:%M")
    except ValueError:
        return ts


def _cli_list(conn: sqlite3.Connection, limit: int) -> None:
    rows = conn.execute(
        "SELECT * FROM runs ORDER BY started_at DESC LIMIT ?", (limit,)
    ).fetchall()
    if not rows:
        print("No runs recorded yet.")
        return
    print(f"{'Run id':24} {'Started':16} {'Status':8} {'Err':>3} {'Skip':>4} {'Warn':>4}  Source / args")
    for r in rows:
        print(
            f"{r['id']:24} {_local(r['started_at']):16} {r['status'] or '':8} "
            f"{r['error_count'] or 0:>3} {r['skip_count'] or 0:>4} {r['warn_count'] or 0:>4}  "
            f"{r['source'] or ''} {r['args'] or ''}".rstrip()
        )


def _cli_show(conn: sqlite3.Connection, run_id: str) -> None:
    run = conn.execute("SELECT * FROM runs WHERE id LIKE ?", (run_id + "%",)).fetchone()
    if not run:
        print(f"No run {run_id!r}")
        return
    rid = run["id"]
    print(f"Run {rid}  ({run['status']})  {_local(run['started_at'])} -> {_local(run['finished_at'])}")
    print(f"  {run['source']} {run['args'] or ''}  on {run['host']}")
    print("\nSteps:")
    for s in conn.execute("SELECT * FROM steps WHERE run_id=? ORDER BY id", (rid,)):
        mark = "OK  " if s["ok"] == 1 else ("FAIL" if s["ok"] == 0 else "....")
        dur = f"{s['duration_s']:.0f}s" if s["duration_s"] is not None else ""
        print(f"  {mark} {dur:>6}  {s['name']}  {s['detail'] or ''}".rstrip())
    print("\nEvents:")
    any_ev = False
    for e in conn.execute("SELECT * FROM events WHERE run_id=? ORDER BY id", (rid,)):
        any_ev = True
        print(f"  {e['kind']:5} {e['step']}: {e['detail']}")
    if not any_ev:
        print("  (none)")
    n_po = conn.execute("SELECT COUNT(*) FROM po_events WHERE run_id=?", (rid,)).fetchone()[0]
    if n_po:
        print(f"\nPO events recorded: {n_po}")


def _cli_stats(conn: sqlite3.Connection, days: int) -> None:
    since = (datetime.now(timezone.utc) - timedelta(days=days)).isoformat()
    runs = conn.execute(
        "SELECT status, COUNT(*) n FROM runs WHERE started_at>=? GROUP BY status", (since,)
    ).fetchall()
    print(f"Last {days} days — runs: " + (", ".join(f"{r['status']}={r['n']}" for r in runs) or "none"))
    print(f"\n{'Step':60} {'Runs':>5} {'Fail':>5} {'Fail%':>6} {'Avg s':>7}")
    for r in conn.execute(
        "SELECT name, COUNT(*) n, SUM(CASE WHEN ok=0 THEN 1 ELSE 0 END) f, AVG(duration_s) d "
        "FROM steps WHERE started_at>=? GROUP BY name ORDER BY f DESC, n DESC",
        (since,),
    ):
        pct = 100.0 * (r["f"] or 0) / r["n"] if r["n"] else 0
        avg = f"{r['d']:.0f}" if r["d"] is not None else ""
        print(f"{r['name'][:60]:60} {r['n']:>5} {r['f'] or 0:>5} {pct:>5.0f}% {avg:>7}")
    print("\nMost common errors:")
    rows = conn.execute(
        "SELECT step, detail, COUNT(*) n FROM events WHERE kind='error' AND ts>=? "
        "GROUP BY step, detail ORDER BY n DESC LIMIT 10",
        (since,),
    ).fetchall()
    for r in rows:
        print(f"  {r['n']:>3}x  {r['step']}: {(r['detail'] or '')[:110]}")
    if not rows:
        print("  (none)")


def main(argv: list[str] | None = None) -> int:
    p = argparse.ArgumentParser(description="Show automation run history.")
    p.add_argument("--last", type=int, default=15, help="List the N most recent runs (default 15).")
    p.add_argument("--show", metavar="RUN_ID", help="Show steps and events for one run (prefix ok).")
    p.add_argument("--stats", metavar="DAYS", type=int, help="Failure rate per step over DAYS.")
    p.add_argument("--where", action="store_true", help="Print the database path and exit.")
    a = p.parse_args(argv)
    if a.where:
        print(db_path())
        return 0
    with closing(connect()) as conn:
        if a.show:
            _cli_show(conn, a.show)
        elif a.stats:
            _cli_stats(conn, a.stats)
        else:
            _cli_list(conn, a.last)
    return 0


if __name__ == "__main__":
    sys.exit(main())
