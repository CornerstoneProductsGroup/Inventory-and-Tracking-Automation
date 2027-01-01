"""CLI: UPS WorldShip Batch Import (wizard start through Import/Export Preview)."""
from __future__ import annotations

import os
import subprocess
import sys
from pathlib import Path

from dotenv import load_dotenv

_HERE = Path(__file__).resolve().parent
_ENV_FILE = _HERE / ".env"


def _load_env() -> None:
    load_dotenv(_ENV_FILE)


def _ensure_pywinauto() -> None:
    try:
        import pywinauto  # noqa: F401
    except ImportError:
        print("[worldship] pywinauto not installed — installing now…", flush=True)
        subprocess.check_call(
            [sys.executable, "-m", "pip", "install", "pywinauto>=0.6.8"],
        )
        import pywinauto  # noqa: F401


def main() -> int:
    import argparse

    parser = argparse.ArgumentParser(description="UPS WorldShip batch import and label save.")
    parser.add_argument(
        "--stop-before-print",
        action="store_true",
        help="Save LabelPDF rows, then leave WorldShip open to print Label1 rows on its own.",
    )
    parser.add_argument(
        "--alt-keys",
        action="store_true",
        help="Kept for the WorldShip Test menu choice. Batch Import already uses Alt, I, I, B.",
    )
    parser.add_argument(
        "--test-labels",
        action="store_true",
        help="Save labels under the WorldShip Test Labels folder instead of the day's label folders.",
    )
    args = parser.parse_args()

    os.chdir(_HERE)
    if str(_HERE) not in sys.path:
        sys.path.insert(0, str(_HERE))
    _load_env()
    # Same save confirmation for menu option 1 and option 4.
    # --test-labels only changes the folder the PDFs are written to.
    os.environ["WORLDSHIP_LABEL_SAVE"] = "1"
    if args.test_labels:
        os.environ["WORLDSHIP_TEST_LABELS"] = "1"

    try:
        _ensure_pywinauto()
    except subprocess.CalledProcessError as exc:
        print(
            f"[worldship] ERROR: could not install pywinauto (exit {exc.returncode}). "
            "Run Inventory Submissions\\Install-Deps.bat manually.",
            flush=True,
        )
        return 1

    from automation.worldship_batch_import import run_worldship_batch_import_start

    if args.test_labels:
        from automation.worldship_label_config import enable_test_label_roots

        test_root = enable_test_label_roots()
        print(f"[worldship] Test labels will be saved under: {test_root}", flush=True)

    try:
        result = run_worldship_batch_import_start(
            stop_before_print=args.stop_before_print,
            open_with_alt_keys=True,
        )
    except Exception as exc:
        print(f"[worldship] ERROR: {exc}", flush=True)
        return 1

    print(
        f"[worldship] Done — {result.record_count} record(s) confirmed; "
        f"{result.labels_saved} label(s) saved.",
        flush=True,
    )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
