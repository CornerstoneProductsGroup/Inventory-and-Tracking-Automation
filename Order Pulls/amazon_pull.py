"""
Amazon Seller Central packing-slip pull for menu 0 (Amazon dry run).

Opens installed Google Chrome, signs in if needed, waits for the
authenticator code when Amazon asks, then:
  Manage Orders -> Seller Fulfilled -> Last 14 days -> select all
  -> Print Packing Slip(s) -> Save as PDF

Saves Amazon <M-D-YYYY> Orders.pdf in the 5-Amazon packing-slip folder.

No orders in the last 14 days means Amazon is done for the day.

Credentials (invoice report/.env or Inventory Submissions/.env):
    AMAZON_SELLER_EMAIL / AMAZON_SELLER_PASSWORD
    aliases: AMAZON_USERNAME, AMAZON_PASSWORD, AMAZON_EMAIL
"""

from __future__ import annotations

import argparse
import base64
import datetime as dt
import logging
import os
import re
import sys
import time
from pathlib import Path

HERE = Path(__file__).resolve().parent
INV_DIR = HERE.parent / "Inventory Submissions"
INVOICE_DIR = HERE.parent / "invoice report"
ENV_FILES = (INVOICE_DIR / ".env", INV_DIR / ".env")
BROWSER_DIR = Path.home() / ".amazon_pull_browser"
PDF_DIR = Path(
    r"\\rygarcorp.com\shares\Cornerstone\Dot Com Packing Slips"
    r"\1-Orders Before Extraction\5-Amazon"
)
HOME_URL = "https://sellercentral.amazon.com/home"
ORDERS_URL = "https://sellercentral.amazon.com/orders-v3?page=1"
DEBUG_HTML = HERE / "amazon_debug.html"
DEBUG_PNG = HERE / "amazon_debug.png"
LOGIN_WAIT_MS = 300_000
ORDER_ID_RE = re.compile(r"\b\d{3}-\d{7}-\d{7}\b")

log = logging.getLogger("amazon")


def _log(msg: str) -> None:
    log.info("%s", msg)


def today_label(day: dt.date | None = None) -> str:
    day = day or dt.date.today()
    return f"{day.month}-{day.day}-{day.year}"


def parse_order_date(raw: str) -> dt.date:
    text = (raw or "").strip()
    for fmt in ("%Y-%m-%d", "%m/%d/%Y", "%m-%d-%Y"):
        try:
            return dt.datetime.strptime(text, fmt).date()
        except ValueError:
            continue
    raise ValueError(f"Invalid date {raw!r}; use YYYY-MM-DD or MM/DD/YYYY.")


def unique_path(path: Path) -> Path:
    if not path.exists():
        return path
    n = 2
    while True:
        candidate = path.with_name(f"{path.stem} ({n}){path.suffix}")
        if not candidate.exists():
            return candidate
        n += 1


def _load_env() -> None:
    try:
        from dotenv import load_dotenv
    except ImportError:
        return
    for env_file in ENV_FILES:
        if env_file.is_file():
            load_dotenv(env_file, override=False)


def _amazon_credentials() -> tuple[str, str]:
    email = (
        os.environ.get("AMAZON_SELLER_EMAIL")
        or os.environ.get("AMAZON_SELLER_USERNAME")
        or os.environ.get("AMAZON_USERNAME")
        or os.environ.get("AMAZON_EMAIL")
        or ""
    ).strip()
    password = (
        os.environ.get("AMAZON_SELLER_PASSWORD")
        or os.environ.get("AMAZON_PASSWORD")
        or ""
    ).strip()
    return email, password


def chrome_executable() -> Path:
    override = (os.environ.get("AMAZON_CHROME_EXE") or "").strip()
    if override:
        path = Path(override)
        if path.is_file():
            return path
        raise RuntimeError(f"AMAZON_CHROME_EXE was not found: {override}")
    roots = [
        os.environ.get("PROGRAMFILES", ""),
        os.environ.get("PROGRAMFILES(X86)", ""),
        os.environ.get("LOCALAPPDATA", ""),
    ]
    for root in roots:
        if not root:
            continue
        cand = Path(root) / "Google" / "Chrome" / "Application" / "chrome.exe"
        if cand.is_file():
            return cand
    raise RuntimeError("Google Chrome is not installed.")


def _dump(page) -> None:
    try:
        DEBUG_HTML.write_text(page.content(), encoding="utf-8")
    except Exception:
        pass
    try:
        page.screenshot(path=str(DEBUG_PNG), full_page=True)
    except Exception:
        pass


def _body_text(page) -> str:
    try:
        return page.inner_text("body") or ""
    except Exception:
        return ""


def _url(page) -> str:
    try:
        return (page.url or "").strip()
    except Exception:
        return ""


def _is_sign_in(page) -> bool:
    url = _url(page).lower()
    if "signin" in url or "/ap/" in url:
        return True
    try:
        if page.locator("#ap_email, #ap_password, input[name='email']").count() > 0:
            return True
    except Exception:
        pass
    return False


def _needs_code(page) -> bool:
    url = _url(page).lower()
    if any(token in url for token in ("/ap/mfa", "approval", "cvf", "otp")):
        return True
    text = _body_text(page).lower()
    needles = (
        "authenticator",
        "enter otp",
        "one time password",
        "two-step verification",
        "approve the notification",
        "enter the code",
        "verification code",
    )
    if any(n in text for n in needles):
        return True
    try:
        if page.locator("#auth-mfa-otpcode, input[name='otpCode'], input[name='code']").count() > 0:
            return True
    except Exception:
        pass
    return False


def _box_y(locator) -> float | None:
    try:
        box = locator.bounding_box()
    except Exception:
        return None
    if not box:
        return None
    return float(box["y"])


def _visible_exact(page, label: str):
    loc = page.get_by_text(re.compile(rf"^{re.escape(label)}$", re.I))
    try:
        count = min(loc.count(), 12)
    except Exception:
        return []
    found = []
    for i in range(count):
        item = loc.nth(i)
        try:
            if item.is_visible():
                found.append(item)
        except Exception:
            continue
    return found


def _click_exact_below(page, label: str, min_y: float) -> bool:
    for item in _visible_exact(page, label):
        y = _box_y(item)
        if y is None or y <= min_y + 4:
            continue
        try:
            item.click(timeout=8_000)
            return True
        except Exception:
            continue
    return False


def _account_switcher(page):
    """Header control that shows the current merchant and marketplace."""
    loc = page.locator("button, [role='button'], a, div, span").filter(
        has_text=re.compile(r"United States", re.I)
    ).filter(has_text=re.compile(r"HomeSelects|EZPOLE", re.I))
    try:
        count = min(loc.count(), 20)
    except Exception:
        count = 0
    best = None
    best_area = None
    for i in range(count):
        item = loc.nth(i)
        try:
            if not item.is_visible():
                continue
            box = item.bounding_box()
        except Exception:
            continue
        if not box:
            continue
        area = float(box["width"]) * float(box["height"])
        if area < 400 or area > 80_000:
            continue
        if best_area is None or area < best_area:
            best = item
            best_area = area
    return best


def _header_account_text(page) -> str:
    switcher = _account_switcher(page)
    if switcher is not None:
        try:
            return re.sub(r"\s+", " ", switcher.inner_text() or "").strip()
        except Exception:
            pass
    return ""


def _header_is_homeselects_us(page) -> bool:
    text = _header_account_text(page)
    return bool(re.search(r"HomeSelects", text, re.I) and re.search(r"United States", text, re.I))


def _account_picker_open(page) -> bool:
    return bool(_visible_exact(page, "Switch Accounts"))


def _open_account_picker(page) -> None:
    if _account_picker_open(page):
        return
    switcher = _account_switcher(page)
    if switcher is not None:
        _log(f"Opening Switch Accounts (currently {_header_account_text(page)!r}).")
        switcher.click(timeout=8_000)
    else:
        clicked = False
        for label in ("EZPOLE Flagpoles", "United States"):
            items = _visible_exact(page, label)
            if not items:
                continue
            items[0].click(timeout=8_000)
            clicked = True
            break
        if not clicked:
            _dump(page)
            raise RuntimeError("Could not open the Amazon account menu.")
    page.wait_for_timeout(800)
    if not _account_picker_open(page):
        _dump(page)
        raise RuntimeError("Amazon Switch Accounts menu did not open.")


def _choose_homeselects_united_states(page) -> bool:
    """Open Switch Accounts and pick HomeSelects, then United States."""
    if _header_is_homeselects_us(page) and not _account_picker_open(page):
        return False
    _open_account_picker(page)
    heading = _visible_exact(page, "Switch Accounts")
    if not heading:
        _dump(page)
        raise RuntimeError("Switch Accounts heading was not visible.")
    menu_y = _box_y(heading[0]) or 0
    _log("Choosing HomeSelects, then United States.")
    if not _click_exact_below(page, "HomeSelects", menu_y):
        _dump(page)
        raise RuntimeError("Could not click HomeSelects in Switch Accounts.")
    page.wait_for_timeout(700)
    home_y = menu_y
    for item in _visible_exact(page, "HomeSelects"):
        y = _box_y(item)
        if y is not None and y > menu_y:
            home_y = y
            break
    if not _click_exact_below(page, "United States", home_y):
        _dump(page)
        raise RuntimeError("Could not click United States under HomeSelects.")
    page.wait_for_timeout(2_500)
    return True


def _ensure_homeselects_united_states(page) -> None:
    if _header_is_homeselects_us(page) and not _account_picker_open(page):
        _log("Amazon account is already HomeSelects / United States.")
        return
    _choose_homeselects_united_states(page)
    if _account_picker_open(page):
        page.keyboard.press("Escape")
        page.wait_for_timeout(500)
    if not _header_is_homeselects_us(page):
        _dump(page)
        current = _header_account_text(page) or "(unknown)"
        raise RuntimeError(f"Amazon account is {current}, not HomeSelects / United States.")
    _log("Amazon account is HomeSelects / United States.")


def _signed_in(page) -> bool:
    if _is_sign_in(page) or _needs_code(page) or _account_picker_open(page):
        return False
    url = _url(page).lower()
    if "sellercentral.amazon.com" not in url:
        return False
    text = _body_text(page).lower()
    return any(
        token in text
        for token in ("seller central", "manage orders", "orders", "performance", "inventory")
    )


def _fill_first(page, selectors: list[str], value: str) -> bool:
    for sel in selectors:
        loc = page.locator(sel).first
        try:
            if loc.count() == 0:
                continue
            loc.wait_for(state="visible", timeout=8_000)
            loc.click(timeout=8_000)
            loc.fill("")
            loc.fill(value)
            return True
        except Exception:
            continue
    return False


def _click_first(page, selectors: list[str], *, timeout_ms: int = 8_000) -> bool:
    for sel in selectors:
        loc = page.locator(sel).first
        try:
            if loc.count() == 0:
                continue
            loc.wait_for(state="visible", timeout=timeout_ms)
            loc.click(timeout=timeout_ms)
            return True
        except Exception:
            continue
    return False


def _submit_login(page, email: str, password: str) -> None:
    _log(f"Entering Amazon email for {email!r}")
    if page.locator("#ap_email").count() > 0:
        if not _fill_first(page, ["#ap_email", "input[name='email']"], email):
            raise RuntimeError("Amazon email field was not ready.")
        _click_first(page, ["#continue", "input#continue", "button:has-text('Continue')"])
        page.wait_for_timeout(1_200)
    if not _fill_first(page, ["#ap_password", "input[name='password']"], password):
        raise RuntimeError(f"Amazon password field was not found ({_url(page)}).")
    if not _click_first(page, ["#signInSubmit", "input#signInSubmit", "button:has-text('Sign in')"]):
        page.keyboard.press("Enter")
    page.wait_for_timeout(2_000)


def _wait_for_login(page, *, email: str, password: str) -> None:
    deadline = time.monotonic() + LOGIN_WAIT_MS / 1000.0
    submitted = False
    last_prompt = 0.0
    while time.monotonic() < deadline:
        if _account_picker_open(page):
            _choose_homeselects_united_states(page)
            continue
        if _signed_in(page):
            _log(f"Amazon signed in ({_url(page)}).")
            return
        if _needs_code(page):
            now = time.monotonic()
            if now - last_prompt >= 15:
                page.bring_to_front()
                _log("Amazon wants the authenticator code. Enter it in the Chrome window.")
                last_prompt = now
            page.wait_for_timeout(1_000)
            continue
        if _is_sign_in(page) and email and password and not submitted:
            _submit_login(page, email, password)
            submitted = True
            continue
        if _is_sign_in(page) and not (email and password):
            now = time.monotonic()
            if now - last_prompt >= 15:
                page.bring_to_front()
                _log("Sign in to Amazon in the Chrome window.")
                last_prompt = now
        page.wait_for_timeout(1_000)
    _dump(page)
    raise RuntimeError(
        "Amazon sign-in did not finish. Enter the authenticator code in Chrome if it asks."
    )


def _ensure_home(page, email: str, password: str):
    _log(f"Opening Amazon home: {HOME_URL}")
    page.goto(HOME_URL, wait_until="domcontentloaded", timeout=120_000)
    page.wait_for_timeout(1_500)
    if not _signed_in(page):
        _wait_for_login(page, email=email, password=password)
        if "sellercentral.amazon.com/home" not in _url(page).lower():
            page.goto(HOME_URL, wait_until="domcontentloaded", timeout=120_000)
            page.wait_for_timeout(1_500)
            if not _signed_in(page):
                _wait_for_login(page, email=email, password=password)
    _ensure_homeselects_united_states(page)
    _log(f"Amazon home is open ({_url(page)}).")
    return page


def _visible_text(page, pattern: str) -> bool:
    loc = page.get_by_text(re.compile(pattern, re.I))
    try:
        count = min(loc.count(), 8)
    except Exception:
        return False
    for i in range(count):
        try:
            if loc.nth(i).is_visible():
                return True
        except Exception:
            continue
    return False


def _click_visible_text(page, pattern: str) -> bool:
    loc = page.get_by_text(re.compile(pattern, re.I))
    try:
        count = min(loc.count(), 8)
    except Exception:
        return False
    for i in range(count):
        item = loc.nth(i)
        try:
            if item.is_visible():
                item.click(timeout=8_000)
                return True
        except Exception:
            continue
    return False


def _ensure_seller_fulfilled(page) -> None:
    page.wait_for_timeout(1_500)
    if _visible_text(page, r"View FBA orders"):
        _log("Already on Seller Fulfilled orders.")
        return
    if _visible_text(page, r"View Seller Fulfilled orders"):
        _log("Switching to Seller Fulfilled orders.")
        if not _click_visible_text(page, r"View Seller Fulfilled orders"):
            raise RuntimeError("Could not click View Seller Fulfilled orders.")
        page.wait_for_timeout(2_000)
        if _visible_text(page, r"View Seller Fulfilled orders") and not _visible_text(
            page, r"View FBA orders"
        ):
            raise RuntimeError("Seller Fulfilled orders page did not open.")
        _log("Seller Fulfilled orders page is open.")
        return
    _log("Seller Fulfilled / FBA switch link was not visible; continuing on the orders page.")


def _date_range_label(page) -> str:
    loc = page.get_by_text(re.compile(r"Date Range:", re.I))
    try:
        if loc.count() > 0:
            return (loc.first.inner_text() or "").strip()
    except Exception:
        pass
    text = _body_text(page)
    match = re.search(r"Date Range:\s*Last\s+\d+\s+days", text, re.I)
    return match.group(0) if match else ""


def _ensure_last_14_days(page) -> None:
    current = _date_range_label(page)
    if re.search(r"Last\s+14\s+days", current, re.I):
        _log("Date range is already Last 14 days.")
        return
    _log(f"Setting date range to Last 14 days (was {current or 'unknown'}).")
    opened = False
    for pattern in (r"Date Range:", r"Last\s+\d+\s+days"):
        if _click_visible_text(page, pattern):
            opened = True
            break
    if not opened:
        dropdown = page.locator("select, kat-dropdown, [aria-haspopup='listbox']").first
        try:
            dropdown.click(timeout=5_000)
            opened = True
        except Exception:
            opened = False
    if not opened:
        _dump(page)
        raise RuntimeError("Could not open the Date Range dropdown.")
    page.wait_for_timeout(600)
    if not _click_visible_text(page, r"Last\s+14\s+days"):
        option = page.get_by_role("option", name=re.compile(r"Last\s+14\s+days", re.I))
        try:
            option.first.click(timeout=5_000)
        except Exception:
            _dump(page)
            raise RuntimeError("Last 14 days was not in the Date Range list.")
    page.wait_for_timeout(2_000)
    current = _date_range_label(page)
    if current and not re.search(r"Last\s+14\s+days", current, re.I):
        _dump(page)
        raise RuntimeError(f"Date range is still {current!r}.")
    _log("Date range is Last 14 days.")


def _order_ids(page) -> list[str]:
    found = ORDER_ID_RE.findall(_body_text(page))
    seen: list[str] = []
    for order_id in found:
        if order_id not in seen:
            seen.append(order_id)
    return seen


def _no_orders(page) -> bool:
    text = _body_text(page).lower()
    empty_phrases = (
        "no orders",
        "0 orders",
        "there are no orders",
        "no results",
        "couldn't find any orders",
        "could not find any orders",
    )
    if any(phrase in text for phrase in empty_phrases) and not _order_ids(page):
        return True
    return not _order_ids(page)


def _select_all_orders(page) -> None:
    header = page.locator(
        "thead input[type='checkbox'], th input[type='checkbox'], "
        "[role='columnheader'] input[type='checkbox']"
    )
    target = None
    try:
        if header.count() > 0:
            target = header.first
    except Exception:
        target = None
    if target is None:
        boxes = page.locator("input[type='checkbox']")
        if boxes.count() == 0:
            raise RuntimeError("No order checkboxes were on the page.")
        target = boxes.first
    try:
        if not target.is_checked():
            target.check(timeout=8_000)
        else:
            _log("All-orders checkbox was already checked.")
    except Exception:
        target.click(timeout=8_000)
    page.wait_for_timeout(800)
    _log("Checked the all-orders box.")


def _packing_slip_button(page):
    return page.locator(
        "input.a-button-input[value='Print Packing Slip(s)'], "
        "input[type='submit'][value='Print Packing Slip(s)']"
    )


def _save_download(download, dest: Path) -> None:
    dest.parent.mkdir(parents=True, exist_ok=True)
    if dest.exists():
        dest.unlink()
    download.save_as(str(dest))
    if not dest.is_file() or dest.stat().st_size < 800:
        raise RuntimeError(f"Packing-slip PDF was not saved: {dest}")
    _log(f"Saved {dest}")


def _save_from_save_as_dialog(dest: Path) -> bool:
    if str(INV_DIR) not in sys.path:
        sys.path.insert(0, str(INV_DIR))
    from automation.windows_save_as import fill_save_as_dialog, find_save_as_dialog_hwnd

    hwnd = find_save_as_dialog_hwnd(log=False)
    if not hwnd:
        return False
    _log("Save popup is open; saving the packing-slip PDF.")
    dest.parent.mkdir(parents=True, exist_ok=True)
    if dest.exists():
        dest.unlink()
    if not fill_save_as_dialog(dest, timeout_s=60, dialog_hwnd=hwnd):
        raise RuntimeError(f"Save As did not write {dest}")
    if not dest.is_file() or dest.stat().st_size < 800:
        raise RuntimeError(f"Packing-slip PDF was not saved: {dest}")
    _log(f"Saved {dest}")
    return True


def _wait_for_packing_slip_page(page):
    deadline = time.monotonic() + 15
    while time.monotonic() < deadline:
        for extra in page.context.pages:
            if extra is not page:
                return extra
        time.sleep(0.3)
    raise RuntimeError("Ctrl+click did not open the packing-slip tab.")


def _amazon_chrome_hwnd() -> int:
    import win32gui

    found: list[int] = []

    def _enum(hwnd, _extra) -> bool:
        if not win32gui.IsWindowVisible(hwnd):
            return True
        title = (win32gui.GetWindowText(hwnd) or "").lower()
        cls = win32gui.GetClassName(hwnd) or ""
        if cls == "Chrome_WidgetWin_1" and "amazon" in title:
            found.append(hwnd)
        return True

    win32gui.EnumWindows(_enum, None)
    return found[0] if found else 0


def _force_foreground(hwnd: int) -> None:
    import win32api
    import win32con
    import win32gui
    import win32process

    if not hwnd:
        return
    try:
        foreground = win32gui.GetForegroundWindow()
        current_tid = win32api.GetCurrentThreadId()
        foreground_tid, _ = win32process.GetWindowThreadProcessId(foreground)
        target_tid, _ = win32process.GetWindowThreadProcessId(hwnd)
        win32process.AttachThreadInput(current_tid, foreground_tid, True)
        win32process.AttachThreadInput(current_tid, target_tid, True)
        win32gui.ShowWindow(hwnd, win32con.SW_RESTORE)
        win32gui.SetForegroundWindow(hwnd)
        win32process.AttachThreadInput(current_tid, foreground_tid, False)
        win32process.AttachThreadInput(current_tid, target_tid, False)
    except Exception:
        try:
            win32gui.SetForegroundWindow(hwnd)
        except Exception:
            pass


def _focus_amazon_chrome() -> None:
    _force_foreground(_amazon_chrome_hwnd())


def _click_screen(x: int, y: int) -> None:
    import ctypes
    import win32api
    import win32con

    try:
        ctypes.windll.user32.SetProcessDPIAware()
    except Exception:
        pass
    win32api.SetCursorPos((int(x), int(y)))
    time.sleep(0.05)
    win32api.mouse_event(win32con.MOUSEEVENTF_LEFTDOWN, 0, 0, 0, 0)
    win32api.mouse_event(win32con.MOUSEEVENTF_LEFTUP, 0, 0, 0, 0)


def _click_print_cancel() -> None:
    """Click Cancel on Chrome's print panel. Escape alone has left that panel open."""
    import win32gui

    hwnd = _amazon_chrome_hwnd()
    if not hwnd:
        _log("Amazon Chrome window was not found for the print Cancel click.")
        return
    _force_foreground(hwnd)
    time.sleep(0.2)
    left, top, right, bottom = win32gui.GetWindowRect(hwnd)
    # Cancel sits at the bottom-right of Chrome's print panel.
    spots = (
        (right - 78, bottom - 46),
        (right - 92, bottom - 52),
        (right - 64, bottom - 40),
    )
    for x, y in spots:
        _log(f"Clicking print Cancel at {x},{y}.")
        _click_screen(x, y)
        time.sleep(0.35)


def _send_ctrl_tab() -> None:
    """Browser-level Ctrl+Tab. Playwright page keys do not change Chrome tabs."""
    import win32api
    import win32con

    win32api.keybd_event(win32con.VK_CONTROL, 0, win32con.KEYEVENTF_KEYUP, 0)
    win32api.keybd_event(win32con.VK_MENU, 0, win32con.KEYEVENTF_KEYUP, 0)
    time.sleep(0.15)
    win32api.keybd_event(win32con.VK_ESCAPE, 0, 0, 0)
    win32api.keybd_event(win32con.VK_ESCAPE, 0, win32con.KEYEVENTF_KEYUP, 0)
    time.sleep(0.15)
    win32api.keybd_event(win32con.VK_CONTROL, 0, 0, 0)
    win32api.keybd_event(win32con.VK_TAB, 0, 0, 0)
    win32api.keybd_event(win32con.VK_TAB, 0, win32con.KEYEVENTF_KEYUP, 0)
    win32api.keybd_event(win32con.VK_CONTROL, 0, win32con.KEYEVENTF_KEYUP, 0)


def _switch_to_packing_slip_tab(page):
    """Ctrl+click opens the packing slips in the next tab. Ctrl+Tab goes to it."""
    slip = _wait_for_packing_slip_page(page)
    _focus_amazon_chrome()
    time.sleep(0.3)
    _send_ctrl_tab()
    time.sleep(1.0)
    _log("Pressed Ctrl+Tab to the packing-slip tab.")
    return slip


def _close_packing_slip_tab(page, slip) -> None:
    if slip is not None:
        try:
            slip.close()
        except Exception:
            pass
    try:
        page.bring_to_front()
    except Exception:
        pass
    _log("Closed the packing-slip tab and returned to Manage Orders.")


def _send_escape() -> None:
    import win32api
    import win32con

    win32api.keybd_event(win32con.VK_ESCAPE, 0, 0, 0)
    win32api.keybd_event(win32con.VK_ESCAPE, 0, win32con.KEYEVENTF_KEYUP, 0)


def _save_packing_slip_tab_pdf(slip, dest: Path) -> None:
    """Close the printer panel, then save the packing-slip tab as PDF."""
    import threading

    dest.parent.mkdir(parents=True, exist_ok=True)
    if dest.exists():
        dest.unlink()
    _log("Closing the printer window so the packing slips can be saved as PDF.")
    _click_print_cancel()
    _send_escape()
    time.sleep(1.0)
    _log("Saving the packing-slip tab as PDF.")

    box: dict = {}

    def _print() -> None:
        try:
            cdp = slip.context.new_cdp_session(slip)
            try:
                cdp.send("Emulation.setEmulatedMedia", {"media": "print"})
            except Exception:
                pass
            box["result"] = cdp.send(
                "Page.printToPDF",
                {"printBackground": True, "preferCSSPageSize": True},
            )
        except Exception as exc:
            box["error"] = exc

    worker = threading.Thread(target=_print, daemon=True)
    worker.start()
    worker.join(25)
    if worker.is_alive():
        raise RuntimeError(
            "Saving the packing-slip PDF timed out. The print window may still be open."
        )
    if box.get("error"):
        raise RuntimeError(f"Could not save the packing-slip PDF: {box['error']}")
    result = box.get("result") or {}
    data = base64.b64decode(result.get("data") or "")
    if len(data) < 800 or not data.startswith(b"%PDF"):
        raise RuntimeError("Packing-slip PDF was empty.")
    dest.write_bytes(data)
    _log(f"Saved {dest}")


def _ctrl_click_and_save_packing_slips(page, dest: Path) -> None:
    """Ctrl+click Print Packing Slip(s), switch to that tab, then Save as PDF."""
    context = page.context
    button = _packing_slip_button(page)
    if button.count() == 0 or not button.first.is_visible():
        raise RuntimeError("Print Packing Slip(s) button was not found.")

    downloads = []

    def _on_download(download) -> None:
        downloads.append(download)

    context.on("download", _on_download)
    try:
        _log("Ctrl+click Print Packing Slip(s).")
        button.first.click(modifiers=["Control"], timeout=10_000)
        slip = _switch_to_packing_slip_tab(page)
        time.sleep(1.5)
        if downloads:
            _log("Packing-slip download started.")
            _save_download(downloads[0], dest)
        else:
            _save_packing_slip_tab_pdf(slip, dest)
        _close_packing_slip_tab(page, slip)
    finally:
        try:
            context.remove_listener("download", _on_download)
        except Exception:
            pass


def _close_extra_pages(context, keep) -> None:
    for extra in list(context.pages):
        if extra is keep:
            continue
        try:
            extra.close()
        except Exception:
            pass


def run_amazon_pull(*, dry_run: bool, order_date: dt.date | None) -> int:
    _load_env()
    email, password = _amazon_credentials()
    date_label = today_label(order_date)
    dest = unique_path(PDF_DIR / f"Amazon {date_label} Orders.pdf")
    chrome = chrome_executable()
    BROWSER_DIR.mkdir(parents=True, exist_ok=True)

    _log(f"Amazon pull {date_label}{' (DRY RUN)' if dry_run else ''}")
    _log(f"Chrome: {chrome}")
    _log(f"Save folder: {PDF_DIR}")

    from playwright.sync_api import sync_playwright

    with sync_playwright() as playwright:
        context = playwright.chromium.launch_persistent_context(
            str(BROWSER_DIR),
            executable_path=str(chrome),
            channel="chrome",
            headless=False,
            accept_downloads=True,
            viewport={"width": 1400, "height": 900},
            ignore_default_args=["--enable-automation"],
            args=[
                "--disable-blink-features=AutomationControlled",
                "--no-first-run",
                "--no-default-browser-check",
            ],
        )
        page = context.pages[0] if context.pages else context.new_page()
        try:
            page = _ensure_home(page, email, password)
            _log(f"Opening Manage Orders: {ORDERS_URL}")
            page.goto(ORDERS_URL, wait_until="domcontentloaded", timeout=120_000)
            page.wait_for_timeout(2_000)
            if not _signed_in(page):
                _wait_for_login(page, email=email, password=password)
                page.goto(ORDERS_URL, wait_until="domcontentloaded", timeout=120_000)
                page.wait_for_timeout(2_000)
            _ensure_homeselects_united_states(page)
            _ensure_seller_fulfilled(page)
            _ensure_last_14_days(page)
            order_ids = _order_ids(page)
            if _no_orders(page):
                _log("No Amazon orders in the last 14 days. Amazon is done for the day.")
                return 0
            _log(f"Amazon orders on this page: {len(order_ids)}")
            for order_id in order_ids:
                _log(f"  {order_id}")
            _select_all_orders(page)
            _ctrl_click_and_save_packing_slips(page, dest)
            _close_extra_pages(context, page)
            page.bring_to_front()
            _log(f"Back on the orders page ({_url(page)}).")
            _log(f"Amazon packing slips saved: {dest.name}")
            return 0
        except Exception:
            _dump(page)
            raise
        finally:
            context.close()


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        description="Amazon Seller Fulfilled packing slips for the last 14 days."
    )
    parser.add_argument("--dry-run", action="store_true", help="Same Amazon packing-slip flow, labeled as a dry run.")
    parser.add_argument("--date", default=None, help="File-name date (YYYY-MM-DD or MM/DD/YYYY). Default today.")
    args = parser.parse_args(argv)

    logging.basicConfig(
        level=logging.INFO,
        format="%(asctime)s %(levelname)s %(message)s",
        handlers=[logging.StreamHandler(sys.stdout)],
    )
    try:
        order_date = parse_order_date(args.date) if args.date else None
    except ValueError as exc:
        _log(f"FAILED: {exc}")
        return 1
    try:
        return run_amazon_pull(dry_run=args.dry_run, order_date=order_date)
    except Exception as exc:
        _log(f"FAILED: {exc}")
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
