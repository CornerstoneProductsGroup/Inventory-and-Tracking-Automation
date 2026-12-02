# FedEx batch shipping (Lowe's Output CSV)

Automates [FedEx Shipping Plus batch uploads](https://www.fedex.com/shippingplus/en-us/shipments-import):

1. Upload today's **Order Splitter** file: `Lowe's M-D-YYYY Output.csv`
2. Wait until **Ready to finalize** shows the shipment count
3. Open the batch (all-shipments list), click the **select all** box, then **FINALIZE → Finalize**
4. Wait for FedEx to create the shipments, then check every row. Any row without a tracking number
   (failed / error / still ready to finalize) is selected on its own and **Finalize** is clicked again.
   This repeats up to 5 passes (`FEDEX_FINALIZE_ATTEMPTS`). If some still fail, the run stops and lists them.
5. For each **vendor** (from `vendor_map_lowes.xlsx`, by SKU in the **REFERENCE** column) select that vendor's
   rows → **PRINT DOCUMENTS → Shipping label(s)** → save one combined PDF:
   - **All vendors** (including warehouse-print):  
     `...\3-Lowe's\1-Fedex Shipping Labels\<Vendor>\Lowe's <Vendor> M-D-YYYY.pdf`
   - **Warehouse-print vendors** also merge into one daily file (same folder as Warehouse Print PDFs):  
     `...\Order Splitter Output\z- Daily Vendor Orders\Lowe's Fedex Labels M-D-YYYY.pdf`
   - Optional: set `FEDEX_WAREHOUSE_LABEL_PRINT_MODE=queue` to copy warehouse PDFs to the Zebra print queue, or `edge` for legacy in-browser print.
6. If a vendor's labels cannot be saved, the run still downloads the shipment report, then ends with an
   error naming those vendors so you can print them from FedEx.
7. After all vendor labels are saved: click **Shipments** in the left menu (under Batch shipping), set **Show** to **50** (`FEDEX_REPORT_PAGE_SIZE`), **select all** → **DOWNLOAD** → **Shipment report (.xlsx file)** → overwrite **`Lowe's Fedex Master.xlsx`** for Lowe's tracking automation

## File locations

| Item | Default path |
|------|----------------|
| Upload CSV | `\\rygarcorp.com\shares\Cornerstone\Dot Com Packing Slips\1-Orders Before Extraction\Order Splitter Output\CSV File Output\Lowe's\Lowe's 6-1-2026 Output.csv` |
| Label PDFs | `\\rygarcorp.com\shares\Cornerstone\Dot Com Packing Slips\3-Lowe's\1-Fedex Shipping Labels\<Vendor>\` |
| Warehouse FedEx labels (daily combined) | `\\rygarcorp.com\shares\Cornerstone\Dot Com Packing Slips\1-Orders Before Extraction\Order Splitter Output\z- Daily Vendor Orders\Lowe's Fedex Labels M-D-YYYY.pdf` |
| Shipment report (tracking) | `\\rygarcorp.com\shares\Cornerstone\Dot Com Packing Slips\1-Orders Before Extraction\Order Splitter Output\z - Lowe's Tracking\Lowe's Fedex Master.xlsx` (overwritten each run) |
| Used-file log | `Inventory Submissions\fedex_upload_state.json` |

## Skip logic (no Lowe's orders)

If the **newest** CSV in the folder is **not** today's date:

- Logs the filename (e.g. last week's file on top)
- If that name is already in `fedex_upload_state.json`, notes it was used before
- **Exits successfully** without opening FedEx (safe for full daily workflow)

## Setup (login credentials)

1. Copy the example env file if you do not have one yet:

   ```powershell
   cd "Inventory Submissions"
   copy .env.example .env
   ```

2. Edit **`Inventory Submissions\.env`** and set your FedEx login (same account you use in the browser):

   ```ini
   FEDEX_USERNAME=your-fedex-login@example.com
   FEDEX_PASSWORD=your-fedex-password
   ```

3. Verify credentials load (no browser):

   ```powershell
   python run_fedex_batch.py --check-credentials
   ```

4. Optional: copy `fedex_batch.example.json` → `fedex_batch.json`.  
   You can put credentials in JSON instead of `.env`, but **`.env` is recommended** (keeps passwords out of git).  
   JSON supports `${FEDEX_USERNAME}` / `${FEDEX_PASSWORD}` placeholders.

5. First full run uses a visible browser (`headless: false` in config) so login can save **`fedex_storage_state.json`** for later runs.

### Retry page in Playwright but normal browser works

FedEx often **blocks Playwright’s bundled Chromium** (automation fingerprint) and shows Retry / failed-to-load even when you type credentials yourself. Your normal Edge/Chrome works because it is not flagged as automation.

The script now defaults to:

- **Installed Microsoft Edge** on Windows (`browser.channel`: `msedge`)
- **Persistent profile** (`Inventory Submissions\fedex_browser_profile`) — cookies behave like your regular browser
- Anti-automation launch flags (`AutomationControlled`, no `--enable-automation`)

Override in `.env` if needed: `FEDEX_BROWSER_CHANNEL=chrome` or `FEDEX_BROWSER_CHANNEL=chromium` (old behavior).

### Recommended when auto-login fails

FedEx often clears or ignores scripted username/password (empty fields, Retry page). Use **manual login** so you type credentials yourself — rules out bad auto-fill.

**Login test only** (no upload; best first step):

```powershell
cd "Inventory Submissions"
python run_fedex_batch.py --login-test
```

Or double-click **`Run FedEx Manual Login.bat`** at the repo root.

The script opens [FedEx secure login](https://www.fedex.com/secure-login/en-us/) (not the batch URL that often shows Retry). Type username/password and MFA in Chromium. Press **Enter** in the console when the batch **Upload** page is visible. On success it saves **`fedex_storage_state.json`**.

**Full batch run with manual sign-in:**

```powershell
python run_fedex_batch.py --manual-login
```

Sign in in the Chromium window (including MFA). When the batch **Upload** page is visible, press **Enter** in the console. The run continues (upload, labels, tracking export) and refreshes **`fedex_storage_state.json`**.

Daily runs (session still valid):

```powershell
python run_fedex_batch.py --skip-auto-login
```

Or set in `.env`: `FEDEX_SKIP_AUTO_LOGIN=1` (never auto-fills password; prompts only if session expired).

6. On first visit, FedEx may show a OneTrust **Accept all cookies** banner. The automation clicks it when present (`#onetrust-accept-btn-handler`). Override with `selectors.cookie_accept` in `fedex_batch.json` if your banner differs.

7. Login uses [FedEx secure login](https://www.fedex.com/secure-login/en-us/) (not the marketing home page). If login fields flash and disappear, set `fedex.login_url` to that URL in `fedex_batch.json`.

## Commands

```powershell
cd "Inventory Submissions"
python run_fedex_batch.py --plan-only
python run_fedex_batch.py
python run_fedex_batch.py --skip-upload
python run_fedex_batch.py --login-test
python run_fedex_batch.py --manual-login
python run_fedex_batch.py --skip-auto-login
```

Menu **F** in `Run Full Workflow.bat` or `Run FedEx Batch.bat`.  
**Manual login test:** `Run FedEx Manual Login.bat`.

## Env overrides

- `FEDEX_FINALIZE_MODE` — `all` (default: select all, Finalize, retry failures) or `vendor` (old flow: finalize and print one vendor at a time)
- `FEDEX_FINALIZE_ATTEMPTS` — Finalize passes before giving up (default 5)
- `FEDEX_FINALIZE_SETTLE_S` — seconds to wait for FedEx after each Finalize click (default 180)
- `FEDEX_BATCH_URL` — batch page (default: shipments-import URL above)
- `FEDEX_LOWES_CSV_PATH` — force a specific CSV
- `FEDEX_LOWES_CSV_DIR` / `FEDEX_LOWES_LABELS_DIR` — path overrides
- `FEDEX_UPLOAD_POLL_TIMEOUT_S` — wait for batch ready (default 600)
- `FEDEX_LABEL_SAVE_TIMEOUT_S` — Save PDF dialog timeout (default 120)
- `FEDEX_LOWES_TRACKING_DIR` — folder for `Lowe's Fedex Master.xlsx` (tracking input)
- `FEDEX_SHIPMENT_REPORT_TIMEOUT_MS` — shipment report download timeout (default 180000)
- `ORDER_SPLITTER_V2_DIR` / `ORDER_SPLITTER_WATCHER_PY` — where to read `WAREHOUSE_VENDORS` (see above)
- `FEDEX_WAREHOUSE_LABEL_PRINTER` — **exact** Windows printer name for warehouse labels (e.g. `Zebra ZP 450`). Auto-detect skips virtual printers (OneNote, Print to PDF). Set this in `.env` on the FedEx PC if labels say “Printed” but nothing comes out.
- `FEDEX_AFTER_ROW_SELECT_MS` — pause after row checkboxes before **Finalize** (default 2000; or `timing.after_row_select_ms` in `fedex_batch.json`)
- `FEDEX_INITIAL_WAIT_MS` — one short wait after first page open (default 1200)
- `FEDEX_AFTER_COOKIE_MS` — pause after Accept cookies (default 600)
- `FEDEX_MICRO_PAUSE_MS` — small pauses between quick login steps (default 350)
- `FEDEX_BROWSER_CHANNEL` — `msedge` (default on Windows), `chrome`, or `chromium` for bundled Playwright browser
- `FEDEX_USE_PERSISTENT_PROFILE` — `1` (default) keeps cookies in `fedex_browser_profile`; set `0` to use `fedex_storage_state.json` only
- `FEDEX_USER_DATA_DIR` — profile folder override
- `selectors.load_retry_button` — detects FedEx “failed to load” / Retry pages (script reloads batch URL instead of clicking Retry)

### Warehouse-print vendors (same as Order Splitter)

FedEx uses the same vendor names as Order Splitter **`WAREHOUSE_VENDORS`** (warehouse print + SOS PDFs).

**Load order:**

1. **Order Splitter** `watcher.py` when present (`C:\OrderSplitter\Order-Splitter-v2\` on your dev PC).
2. **`Inventory Submissions\warehouse_vendors.json`** — used on **WorldShip** and any PC without Order Splitter. Keep this file in sync when you change the list in Order Splitter, then `git pull` on WorldShip.
3. Optional copy on the share: `...\Vendor Maps for SKUs\warehouse_vendors.json` (same JSON format).

Override paths:

- `ORDER_SPLITTER_V2_DIR` / `ORDER_SPLITTER_WATCHER_PY`
- `FEDEX_WAREHOUSE_VENDORS_FILE` — force a specific JSON file

Vendor names must match the **Vendor** column in `vendor_map_lowes.xlsx` exactly (e.g. `Post Protector-Here`).
