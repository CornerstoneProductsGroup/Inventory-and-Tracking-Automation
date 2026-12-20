# Order Reconciliation and Run History

Two read-only tools that sit next to the automation. Neither one opens a browser or submits anything.

## Run history

Every run of `run_full_workflow.py`, `run_scheduled_workflow.py` and `reconcile.py` is saved permanently:
each step (passed or failed, how long it took), every skip, error and warning, and per-PO events
such as "Lowe's tracking submitted".

* Database: `%LOCALAPPDATA%\Cornerstone Automation\history.db` on the PC that runs the automation.
  It is **not** in the repo and is never pushed or pulled.
* To move it, set `AUTOMATION_HISTORY_DB=C:\path\history.db` in `Inventory Submissions\.env`.
  Keep it on a local disk: SQLite files in OneDrive or on a network share can corrupt.
* To turn it off: `AUTOMATION_HISTORY_DISABLED=1`.
* If the database can't be written, the automation keeps running and prints one warning.

View it with **Show Run History.bat**, or:

```
cd "Inventory Submissions"
python -m automation.run_history                # last 15 runs
python -m automation.run_history --stats 30     # failure rate per step, last 30 days
python -m automation.run_history --show 2026121 # one run (first characters of the id)
```

The last 30 runs are also on the **Recent Runs** sheet of each reconciliation report, so you can
see them from any PC that can open the share.

## Order reconciliation

Follows each PO through four stages and lists the stuck ones:

| Stage | Where it comes from |
|---|---|
| Ordered | Order CSVs: `6-CSV Order Files\<Retailer>` and Order Splitter `CSV File Output\<Retailer>` |
| Labeled | `Lowe's Fedex Master.xlsx` (PO col C, tracking col E) and WorldShip `UPS_CSV_EXPORT.csv` (PO col A, tracking col B) |
| Tracking submitted | Run history. Recorded for Lowe's ship-to-store and ship-to-customer today |
| Invoiced | `Invoice Reports\<Retailer>\<Retailer> Invoice Report M-D-YYYY.xlsx` |

The carrier files are overwritten every day, so each run copies what it finds into the history
database. The report gets more complete the longer it runs.

### What gets flagged

| Severity | Problem |
|---|---|
| High | Order has no tracking after `label_grace_business_days` (default 1) |
| Medium | Shipped but not invoiced after `invoice_grace_business_days` (default 3) |
| Medium | Same tracking number on two different POs |
| Low | Tracking found for a PO that isn't in any order file that was read |

Weekdays count as business days. Holidays are not skipped yet.

### Running it

* Runs automatically as the last step of the 5 AM schedule (`scheduled_workflow.json` → `reconciliation`).
* Manually: **Run Reconciliation.bat**, or `python Reconciliation\reconcile.py --date 2026-12-18`.
* Report: `Reconciliation M-D-YYYY.xlsx` in
  `\\rygarcorp.com\shares\Cornerstone\Automation`
  (falls back to `Reconciliation\output\` if the share can't be reached).
  Sheets: Exceptions, Summary, All Orders, Recent Runs, Sources.

### First run: check the columns

The PO column in the order and invoice files is found by header name. Run
**Run Reconciliation (Inspect).bat** once on the run PC. It lists every file it matched and the
column it used, and writes nothing. If a file shows `PO column not found` or the wrong column, set
`order_po_column` / `invoice_po_column` for that retailer in `reconcile_config.json`, using
either a header name (`"PO Number"`) or a column letter (`"C"`). The **Sources** sheet of every
report shows the same information.

All paths, grace periods and the lookback window (`lookback_days`, default 21) are in
`reconcile_config.json`. Edit the file on the dev PC, run Push-All, then run Pull-All on the run PC.

### Adding "tracking submitted" for another retailer

Call this right after a successful submit:

```python
from automation.run_history import record_po_event
record_po_event("tracking_submitted", po_number, retailer="depot", tracking=tracking_number,
                source="Depot tracking")
```

Retailer keys: `depot`, `thdso`, `lowes`, `tractor`, `grainger`.
