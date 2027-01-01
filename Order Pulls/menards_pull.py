"""
Menards Partners check for menu 0 (Menards and Menards dry run).

Signs in, opens the greeting page, then Orders > New Orders. When that page
says there are no new orders to accept, the browser closes.

Credentials live in Inventory Submissions/.env:
    MENARDS_USERNAME, MENARDS_PASSWORD
"""

from __future__ import annotations

import argparse
import hashlib
import io
import json
import os
import re
import sys
import urllib.error
import urllib.parse
import urllib.request
from dataclasses import dataclass, field
from datetime import date
from pathlib import Path

HERE = Path(__file__).resolve().parent
ENV_FILE = HERE.parent / "Inventory Submissions" / ".env"
LOGIN_URL = "https://partners.menard-inc.com/partners/login.html"
GREETING_URL = "https://partners.menard-inc.com/partners/greeting.html"
NO_NEW_ORDERS = "There are currently no new orders to accept."
PDF_ROOT_DEFAULT = Path(
    r"\\rygarcorp.com\shares\Cornerstone\Dot Com Packing Slips\20 - Menards"
)
VENDOR_MAP_DIR = Path(
    r"\\rygarcorp.com\shares\Cornerstone\Automation\Vendor Maps for SKUs"
)
BROWSER_DIR = Path.home() / ".menards_pull_browser"
VEEQO_BROWSER_DIR = Path.home() / ".veeqo_order_browser"
MANIFEST_PATH = HERE / "menards_pull_manifest.json"
DEBUG_HTML = HERE / "menards_debug.html"
DEBUG_PNG = HERE / "menards_debug.png"
VEEQO_DEBUG_HTML = HERE / "veeqo_debug.html"
VEEQO_DEBUG_PNG = HERE / "veeqo_debug.png"
VEEQO_API = "https://api.veeqo.com"
VEEQO_APP = "https://app.veeqo.com"

PO_RE = re.compile(r"\b(MCOM\d+)\b", re.I)
CITY_RE = re.compile(
    r"^(?P<city>.+),\s*(?P<state>[A-Z]{2})\s+(?P<zip>\d{5}(?:-\d{4})?)$"
)
LINE_RE = re.compile(
    r"(?P<qty>\d+)\s+(?P<price>[\d,]+\.\d+)\s+Each\s+[\d,]+\.\d+\s+"
    r"Vendor Part #:\s*(?P<sku>\S+)",
    re.I,
)


def _log(msg: str) -> None:
    print(f"[menards] {msg}", flush=True)


def today_label(day: date | None = None) -> str:
    day = day or date.today()
    return f"{day.month}-{day.day}-{day.year}"


def _load_env() -> None:
    try:
        from dotenv import load_dotenv

        load_dotenv(ENV_FILE, override=False)
    except Exception as exc:
        _log(f"Could not load {ENV_FILE}: {exc}")


def unique_path(path: Path) -> Path:
    if not path.exists():
        return path
    n = 2
    while True:
        candidate = path.with_name(f"{path.stem} ({n}){path.suffix}")
        if not candidate.exists():
            return candidate
        n += 1


@dataclass
class MenardsLine:
    sku: str
    qty: int
    price: float


@dataclass
class MenardsOrder:
    po: str
    first_name: str
    last_name: str
    address1: str
    address2: str
    city: str
    state: str
    zip_code: str
    phone: str
    lines: list[MenardsLine] = field(default_factory=list)

    def ship_ready(self) -> bool:
        return bool(
            self.po
            and self.first_name
            and self.last_name
            and self.address1
            and self.city
            and self.state
            and self.zip_code
            and self.lines
        )


def parse_order_text(text: str) -> MenardsOrder | None:
    """Read a Menards purchase-order PDF (or the same text on the order page)."""
    po_match = PO_RE.search(text or "")
    ship_match = re.search(
        r"Ship To:\s*(.*?)(?:\n\s*Phone:|\n\s*Bill To:)",
        text or "",
        re.S | re.I,
    )
    if not po_match or not ship_match:
        return None
    lines = [ln.strip() for ln in ship_match.group(1).splitlines() if ln.strip()]
    if lines and lines[0].lower() == "guest":
        lines = lines[1:]
    city_at = next((i for i, ln in enumerate(lines) if CITY_RE.match(ln)), None)
    if city_at is None or city_at < 2:
        return None
    city_match = CITY_RE.match(lines[city_at])
    assert city_match is not None
    name = lines[0]
    if "," in name:
        last, first = [part.strip() for part in name.split(",", 1)]
    else:
        parts = name.split()
        first = parts[0]
        last = " ".join(parts[1:]) or parts[0]
    streets = lines[1:city_at]
    phone_match = re.search(
        r"Ship To:.*?Phone:\s*([0-9][0-9\-(). ]{6,})",
        text,
        re.S | re.I,
    )
    order = MenardsOrder(
        po=po_match.group(1).upper(),
        first_name=first,
        last_name=last,
        address1=streets[0],
        address2=" ".join(streets[1:]),
        city=city_match.group("city").strip(),
        state=city_match.group("state"),
        zip_code=city_match.group("zip"),
        phone=re.sub(r"\s+", "", phone_match.group(1)) if phone_match else "",
    )
    for match in LINE_RE.finditer(text):
        order.lines.append(
            MenardsLine(
                sku=match.group("sku").strip().upper(),
                qty=int(match.group("qty")),
                price=float(match.group("price").replace(",", "")),
            )
        )
    return order


def pdf_text(data: bytes) -> str:
    from pypdf import PdfReader

    reader = PdfReader(io.BytesIO(data))
    return "\n".join((page.extract_text() or "") for page in reader.pages)


def load_vendor_map() -> dict[str, str]:
    """Model Number -> vendor folder. Menards vendor parts match the Home Depot map."""
    _load_env()
    override = (os.environ.get("MENARDS_VENDOR_MAP") or "").strip()
    candidates = []
    if override:
        candidates.append(Path(override))
    candidates.append(VENDOR_MAP_DIR / "vendor_map_menards.xlsx")
    candidates.append(VENDOR_MAP_DIR / "vendor_map_hd-hdso-tsc.xlsx")
    candidates.append(VENDOR_MAP_DIR / "vendor_map_hd.xlsx")
    path = next((item for item in candidates if item.is_file()), None)
    if path is None:
        raise FileNotFoundError(
            "No Menards vendor map. Expected vendor_map_menards.xlsx or "
            f"vendor_map_hd-hdso-tsc.xlsx in {VENDOR_MAP_DIR}"
        )
    from openpyxl import load_workbook

    wb = load_workbook(path, read_only=True, data_only=True)
    ws = wb.active
    rows = ws.iter_rows(values_only=True)
    header = [str(cell or "").strip().lower() for cell in next(rows)]
    try:
        sku_at = next(i for i, name in enumerate(header) if name in ("model number", "sku", "model"))
        vendor_at = header.index("vendor")
    except (ValueError, StopIteration) as exc:
        wb.close()
        raise RuntimeError(f"Vendor map {path.name} is missing a SKU and Vendor column.") from exc
    mapping: dict[str, str] = {}
    for row in rows:
        sku = str(row[sku_at] or "").strip().upper()
        vendor = str(row[vendor_at] or "").strip()
        if sku and vendor:
            mapping[sku] = vendor
    wb.close()
    _log(f"Vendor map {path.name}: {len(mapping)} SKU(s).")
    return mapping


def pdf_root() -> Path:
    _load_env()
    raw = (os.environ.get("MENARDS_PDF_ROOT") or "").strip()
    return Path(raw) if raw else PDF_ROOT_DEFAULT


def save_pdf(data: bytes, vendor: str, kind: str, date_label: str) -> Path:
    folder = pdf_root() / vendor
    folder.mkdir(parents=True, exist_ok=True)
    name = "Order" if kind == "order" else "Label"
    dest = unique_path(folder / f"Menards {date_label} {name}.pdf")
    dest.write_bytes(data)
    _log(f"Saved {vendor} {name} -> {dest}")
    return dest


class VeeqoClient:
    def __init__(self, api_key: str) -> None:
        self.api_key = api_key
        self._sellables: dict[str, int] = {}
        self.channel_id: int | None = None
        self.delivery_method_id: int | None = None

    def _request(self, method: str, path: str, payload: dict | None = None) -> object:
        body = None if payload is None else json.dumps(payload).encode("utf-8")
        req = urllib.request.Request(
            VEEQO_API + path,
            data=body,
            method=method,
            headers={
                "x-api-key": self.api_key,
                "Accept": "application/json",
                "Content-Type": "application/json",
            },
        )
        try:
            with urllib.request.urlopen(req, timeout=60) as resp:
                raw = resp.read().decode("utf-8")
        except urllib.error.HTTPError as exc:
            detail = exc.read().decode("utf-8", errors="replace")[:500]
            raise RuntimeError(f"Veeqo {method} {path} failed ({exc.code}): {detail}") from exc
        return json.loads(raw) if raw else None

    def prepare(self) -> None:
        _load_env()
        channel = (os.environ.get("VEEQO_CHANNEL_ID") or "").strip()
        method = (os.environ.get("VEEQO_DELIVERY_METHOD_ID") or "").strip()
        if channel:
            self.channel_id = int(channel)
        else:
            channels = self._request("GET", "/channels?type_code=direct")
            if not isinstance(channels, list) or not channels:
                raise RuntimeError("Veeqo has no direct store. Set VEEQO_CHANNEL_ID.")
            chosen = next(
                (item for item in channels if "menard" in str(item.get("name") or "").lower()),
                channels[0],
            )
            self.channel_id = int(chosen["id"])
            _log(f"Veeqo store: {chosen.get('name')} ({self.channel_id}).")
        if method:
            self.delivery_method_id = int(method)
        else:
            methods = self._request("GET", "/delivery_methods")
            if not isinstance(methods, list) or not methods:
                raise RuntimeError("Veeqo has no delivery method. Set VEEQO_DELIVERY_METHOD_ID.")
            self.delivery_method_id = int(methods[0]["id"])
            _log(f"Veeqo delivery method: {methods[0].get('name')} ({self.delivery_method_id}).")

    def existing_order_id(self, po: str) -> int | None:
        query = urllib.parse.urlencode({"query": po, "page_size": 25})
        found = self._request("GET", f"/orders?{query}")
        if not isinstance(found, list):
            return None
        for item in found:
            if str(item.get("number") or "").strip().upper() == po.upper():
                return int(item["id"])
        return None

    def sellable_id(self, sku: str) -> int | None:
        key = sku.upper()
        if key in self._sellables:
            return self._sellables[key]
        query = urllib.parse.urlencode({"query": sku, "page_size": 25})
        products = self._request("GET", f"/products?{query}")
        if isinstance(products, list):
            for product in products:
                for sellable in product.get("sellables") or []:
                    code = str(sellable.get("sku_code") or "").strip().upper()
                    if code == key:
                        self._sellables[key] = int(sellable["id"])
                        return self._sellables[key]
        return None

    def _address(self, order: MenardsOrder) -> dict:
        return {
            "first_name": order.first_name,
            "last_name": order.last_name,
            "address1": order.address1,
            "address2": order.address2,
            "city": order.city,
            "state": order.state,
            "zip": order.zip_code,
            "country": "US",
            "phone": order.phone,
        }

    def _customer_id(self, order: MenardsOrder) -> int:
        created = self._request(
            "POST",
            "/customers",
            {
                "customer": {
                    "phone": order.phone,
                    "billing_address_attributes": self._address(order),
                }
            },
        )
        if not isinstance(created, dict) or not created.get("id"):
            raise RuntimeError(f"Veeqo did not return a customer id for {order.po}.")
        return int(created["id"])

    def ensure_ship_to(self, order_id: int, order: MenardsOrder) -> None:
        current = self._request("GET", f"/orders/{order_id}")
        deliver = current.get("deliver_to") if isinstance(current, dict) else None
        if isinstance(deliver, dict) and deliver.get("address1"):
            return
        self._request(
            "PUT",
            f"/orders/{order_id}",
            {"order": {"deliver_to_attributes": self._address(order)}},
        )
        checked = self._request("GET", f"/orders/{order_id}")
        deliver = checked.get("deliver_to") if isinstance(checked, dict) else None
        if not isinstance(deliver, dict) or not deliver.get("address1"):
            raise RuntimeError(f"Veeqo order {order_id} was created without a ship-to address.")

    def create_order(self, order: MenardsOrder, line_ids: list[tuple[int, MenardsLine]]) -> int:
        payload = {
            "order": {
                "channel_id": self.channel_id,
                "customer_id": self._customer_id(order),
                "number": order.po,
                "send_notification_email": False,
                "delivery_method_id": self.delivery_method_id,
                "deliver_to_attributes": self._address(order),
                "line_items_attributes": [
                    {
                        "sellable_id": sellable_id,
                        "quantity": line.qty,
                        "price_per_unit": f"{line.price:.2f}",
                    }
                    for sellable_id, line in line_ids
                ],
                "employee_notes_attributes": [
                    {"text": f"Created from Menards purchase order {order.po}."}
                ],
            }
        }
        created = self._request("POST", "/orders", payload)
        if not isinstance(created, dict) or not created.get("id"):
            raise RuntimeError(f"Veeqo did not return an order id for {order.po}.")
        order_id = int(created["id"])
        self.ensure_ship_to(order_id, order)
        return order_id


class VeeqoWeb:
    """Create the order in the Veeqo website after the authenticator-app code."""

    def __init__(self, page) -> None:
        self.page = page

    def sign_in(self, email: str, password: str) -> None:
        page = self.page
        page.goto(f"{VEEQO_APP}/orders", wait_until="domcontentloaded", timeout=60_000)
        page.wait_for_timeout(1_500)
        if self._in_app():
            _log("Veeqo is already signed in.")
            return
        page.goto(f"{VEEQO_APP}/signin", wait_until="domcontentloaded", timeout=60_000)
        email_box = page.get_by_role("textbox", name=re.compile(r"^email$", re.I))
        email_box.wait_for(timeout=30_000)
        email_box.fill(email)
        page.get_by_role("textbox", name=re.compile(r"^password$", re.I)).fill(password)
        page.get_by_role("button", name=re.compile(r"^login$", re.I)).click()
        page.bring_to_front()
        _log("Veeqo password sent. Enter the 6-digit code from your authenticator app in the Veeqo window.")
        self._wait_for_app()

    def _wait_for_app(self) -> None:
        elapsed = 0
        while elapsed < 300_000:
            if self._in_app():
                _log(f"Veeqo signed in ({self.page.url}).")
                return
            self._submit_authenticator_code()
            if elapsed in (20_000, 60_000, 120_000, 180_000):
                self.page.bring_to_front()
                _log("Waiting for the 6-digit code from your authenticator app in the Veeqo window.")
            self.page.wait_for_timeout(1_000)
            elapsed += 1_000
        self._dump()
        raise RuntimeError(
            "Veeqo sign-in did not finish. Enter the code from your authenticator app "
            "when the Veeqo window asks for it."
        )

    def _submit_authenticator_code(self) -> None:
        page = self.page
        single_digits = 0
        six_digit_box = False
        try:
            boxes = page.get_by_role("textbox")
            count = min(boxes.count(), 8)
        except Exception:
            return
        for index in range(count):
            box = boxes.nth(index)
            try:
                if not box.is_visible():
                    continue
                value = re.sub(r"\s+", "", box.input_value())
            except Exception:
                continue
            if re.fullmatch(r"\d{6}", value):
                six_digit_box = True
            elif re.fullmatch(r"\d", value):
                single_digits += 1
        if not six_digit_box and single_digits < 6:
            return
        for name in (r"^verify$", r"^continue$", r"^submit$"):
            button = page.get_by_role("button", name=re.compile(name, re.I))
            try:
                if button.count() and button.first.is_visible():
                    button.first.click()
                    return
            except Exception:
                continue

    def _login_wall(self) -> bool:
        url = self.page.url.lower()
        if "/signin" in url or "/sign-in" in url:
            return True
        if self._textbox_visible(r"^password$") and "welcome back" in _body_text(self.page).lower():
            return True
        if self._textbox_visible(r"code|authenticator|otp|verification"):
            return True
        text = _body_text(self.page).lower()
        return "authenticator app" in text or "6-digit" in text or "6 digit" in text

    def _in_app(self) -> bool:
        if self._login_wall():
            return False
        if "app.veeqo.com" not in self.page.url.lower():
            return False
        text = _body_text(self.page).lower()
        return any(word in text for word in ("order", "shipment", "product", "dashboard"))

    def _textbox_visible(self, pattern: str) -> bool:
        box = self.page.get_by_role("textbox", name=re.compile(pattern, re.I))
        try:
            return box.count() > 0 and box.first.is_visible()
        except Exception:
            return False

    def _dump(self) -> None:
        _dump_debug(self.page, VEEQO_DEBUG_HTML, VEEQO_DEBUG_PNG)

    def _fill_labeled(self, pattern: str, value: str) -> bool:
        if not value:
            return False
        page = self.page
        for getter in (
            lambda: page.get_by_label(re.compile(pattern, re.I)),
            lambda: page.get_by_placeholder(re.compile(pattern, re.I)),
            lambda: page.get_by_role("textbox", name=re.compile(pattern, re.I)),
        ):
            try:
                loc = getter()
                count = loc.count()
            except Exception:
                continue
            for index in range(min(count, 4)):
                node = loc.nth(index)
                try:
                    if node.is_visible():
                        node.fill(value)
                        return True
                except Exception:
                    continue
        return False

    def _click_named(self, pattern: re.Pattern[str]) -> bool:
        return _click(self.page, pattern)

    def create_order(self, order: MenardsOrder) -> str:
        page = self.page
        page.goto(f"{VEEQO_APP}/orders", wait_until="domcontentloaded", timeout=60_000)
        page.wait_for_timeout(1_500)
        if not self._in_app():
            self._dump()
            raise RuntimeError("Veeqo left the orders page before the order could be created.")
        search = page.get_by_role("searchbox")
        if search.count() == 0:
            search = page.get_by_placeholder(re.compile(r"search", re.I))
        try:
            if search.count() and search.first.is_visible():
                search.first.fill(order.po)
                search.first.press("Enter")
                page.wait_for_timeout(2_000)
                link = page.get_by_role("link", name=re.compile(re.escape(order.po), re.I))
                if link.count() and link.first.is_visible():
                    _log(f"{order.po}: Veeqo already has this purchase order.")
                    return order.po
        except Exception:
            pass

        if not self._click_named(re.compile(r"new order|create order", re.I)):
            self._dump()
            raise RuntimeError("The Veeqo orders page has no New order button.")
        page.wait_for_timeout(1_500)
        if not self._fill_labeled(r"first name", order.first_name):
            self._click_named(re.compile(r"create advanced order|advanced order", re.I))
            page.wait_for_timeout(1_500)
        filled = [
            self._fill_labeled(r"first name", order.first_name),
            self._fill_labeled(r"last name", order.last_name),
            self._fill_labeled(r"address line 1|address 1|street", order.address1),
        ]
        if not any(filled):
            self._dump()
            raise RuntimeError("Veeqo opened New order, but the ship-to fields were not on the page.")
        self._fill_labeled(r"address line 2|address 2|apartment|apt", order.address2)
        self._fill_labeled(r"^city", order.city)
        self._fill_labeled(r"^state|^region", order.state)
        self._fill_labeled(r"zip|postal", order.zip_code)
        self._fill_labeled(r"^phone", order.phone)
        self._fill_labeled(r"order number|reference|po number", order.po)
        country = page.get_by_label(re.compile(r"^country$", re.I))
        try:
            if country.count() and country.first.is_visible():
                country.first.select_option(label=re.compile(r"United States|^US$", re.I))
        except Exception:
            self._fill_labeled(r"^country$", "United States")
        store = page.get_by_label(re.compile(r"store|channel", re.I))
        try:
            if store.count() and store.first.is_visible():
                store.first.select_option(label=re.compile(r"menard", re.I))
        except Exception:
            pass
        added = 0
        for line in order.lines:
            if self._add_product(line):
                added += 1
            else:
                _log(f"{order.po}: could not add Veeqo product {line.sku} from the catalog.")
        note = f"Created from Menards purchase order {order.po}."
        if added < len(order.lines):
            skus = ", ".join(f"{line.sku} x {line.qty}" for line in order.lines)
            note += f" Vendor parts: {skus}."
        self._fill_labeled(r"internal note|employee note|note", note)
        self._leave_customer_email_off()
        if not self._click_named(re.compile(r"save order|^create order$", re.I)):
            self._dump()
            raise RuntimeError("Veeqo ship-to was filled, but Save order was not on the page.")
        page.wait_for_timeout(2_500)
        match = re.search(r"/orders/(\d+)", page.url)
        if match:
            return match.group(1)
        body = _body_text(page)
        match = re.search(r"order\s*#\s*(\d+)", body, re.I)
        if match:
            return match.group(1)
        if order.po.lower() in body.lower():
            return order.po
        self._dump()
        raise RuntimeError(f"{order.po}: Veeqo did not show the new order after Save.")

    def _add_product(self, line: MenardsLine) -> bool:
        page = self.page
        box = page.get_by_placeholder(re.compile(r"product|sku|search catalog", re.I))
        if box.count() == 0:
            box = page.get_by_role("combobox", name=re.compile(r"product|sku", re.I))
        try:
            if box.count() == 0 or not box.first.is_visible():
                return False
            box.first.fill(line.sku)
            page.wait_for_timeout(1_200)
        except Exception:
            return False
        option = page.get_by_role("option", name=re.compile(re.escape(line.sku), re.I))
        if option.count() == 0:
            option = page.get_by_text(re.compile(rf"\b{re.escape(line.sku)}\b", re.I))
        try:
            if option.count() == 0 or not option.first.is_visible():
                return False
            option.first.click()
        except Exception:
            return False
        page.wait_for_timeout(500)
        qty = page.get_by_role("spinbutton")
        try:
            if qty.count() and qty.last.is_visible():
                qty.last.fill(str(line.qty))
        except Exception:
            pass
        return True

    def _leave_customer_email_off(self) -> None:
        box = self.page.get_by_role(
            "checkbox",
            name=re.compile(r"email|notification", re.I),
        )
        try:
            count = min(box.count(), 4)
        except Exception:
            return
        for index in range(count):
            node = box.nth(index)
            try:
                if node.is_visible() and node.is_checked():
                    node.uncheck()
            except Exception:
                continue


def _frames(page):
    frames = list(page.frames)
    return frames or [page.main_frame]


def _body_text(page) -> str:
    chunks: list[str] = []
    for frame in _frames(page):
        try:
            chunks.append(frame.inner_text("body"))
        except Exception:
            continue
    return "\n".join(chunks)


def _click(page, pattern: re.Pattern[str]) -> bool:
    for frame in _frames(page):
        for role in ("link", "button", "menuitem"):
            try:
                loc = frame.get_by_role(role, name=pattern)
                count = loc.count()
            except Exception:
                continue
            for index in range(min(count, 6)):
                node = loc.nth(index)
                try:
                    if node.is_visible():
                        node.click(timeout=8_000)
                        return True
                except Exception:
                    continue
    return False


def _po_numbers(page) -> list[str]:
    found: list[str] = []
    seen: set[str] = set()
    for match in PO_RE.finditer(_body_text(page)):
        po = match.group(1).upper()
        if po not in seen:
            seen.add(po)
            found.append(po)
    return found


def _dump_debug(page, html_path: Path = DEBUG_HTML, png_path: Path = DEBUG_PNG) -> None:
    try:
        html_path.write_text(page.content(), encoding="utf-8")
        page.screenshot(path=str(png_path), full_page=True)
        _log(f"Saved {html_path.name} and {png_path.name} for the current page.")
    except Exception as exc:
        _log(f"Could not save the debug page: {exc}")


def _first_visible(locator):
    try:
        count = min(locator.count(), 8)
    except Exception:
        return None
    for index in range(count):
        node = locator.nth(index)
        try:
            if node.is_visible():
                return node
        except Exception:
            continue
    return None


def _partner_access_portal(page) -> bool:
    """PingOne launcher at /myapps, with the Partners application tile."""
    if _login_form_visible(page):
        return False
    url = page.url.lower()
    if "greeting.html" in url or "/signon" in url:
        return False
    if "/myapps" in url or "partnerslogin.menard-inc.com" in url:
        return True
    text = _body_text(page).lower()
    if "partners access" in text:
        return True
    return "all applications" in text and "favorites" in text


def _partners_targets(page) -> list:
    """Click the Partners icon. The word under it is a label, and the header is Menards Partners."""
    found = []
    seen: set[int] = set()

    def add(node) -> None:
        if node is None:
            return
        key = id(node)
        if key in seen:
            return
        seen.add(key)
        found.append(node)

    for frame in _frames(page):
        label = _first_visible(frame.get_by_text(re.compile(r"^\s*partners\s*$", re.I)))
        if label is not None:
            card = label.locator("xpath=ancestor::*[.//img or .//button or .//a][1]")
            try:
                if card.count():
                    add(_first_visible(card.locator("img, button, a, [role='button'], [role='link']")))
            except Exception:
                pass
            add(label)
        for role in ("link", "button"):
            add(_first_visible(frame.get_by_role(role, name=re.compile(r"^partners$", re.I))))
    return found


def _follow_click(page, node):
    """Click a tile. PingOne opens the application in a new tab."""
    context = page.context
    before = {id(item) for item in context.pages}
    url_before = page.url
    opened = None
    try:
        with context.expect_page(timeout=10_000) as popped:
            node.click(timeout=8_000, force=True)
        opened = popped.value
    except Exception:
        page.wait_for_timeout(1_500)
        for item in context.pages:
            if id(item) not in before:
                opened = item
                break
        if opened is None and page.url != url_before:
            opened = page
    if opened is None:
        raise RuntimeError("The Partners tile did not open the Partners site.")
    try:
        opened.wait_for_load_state("domcontentloaded", timeout=60_000)
        opened.bring_to_front()
    except Exception:
        pass
    _log(f"Partners tile opened {opened.url}.")
    return opened


def _click_partners_icon(page):
    """The green M above the Partners label is the control. The word itself does not launch the app."""
    label = None
    for frame in _frames(page):
        label = _first_visible(frame.get_by_text(re.compile(r"^\s*partners\s*$", re.I)))
        if label is not None:
            break
    if label is None:
        raise RuntimeError("The Partners label is not on the Partner Access page.")
    box = label.bounding_box()
    if not box:
        raise RuntimeError("The Partners label has no position on the page.")
    x = box["x"] + box["width"] / 2
    context = page.context
    last_page = page
    for offset in (32, 52, 72):
        y = box["y"] - offset
        if y < 1:
            continue
        before = {id(item) for item in context.pages}
        url_before = page.url
        opened = None
        try:
            with context.expect_page(timeout=8_000) as popped:
                page.mouse.click(x, y)
            opened = popped.value
        except Exception:
            page.wait_for_timeout(800)
            for item in context.pages:
                if id(item) not in before:
                    opened = item
                    break
            if opened is None and page.url != url_before:
                opened = page
        if opened is None:
            continue
        try:
            opened.wait_for_load_state("domcontentloaded", timeout=60_000)
            opened.bring_to_front()
        except Exception:
            pass
        _log(f"Partners icon opened {opened.url}.")
        if opened is not page or not _partner_access_portal(opened):
            return opened
        last_page = opened
    return last_page


def _open_partners_app(page):
    _log("Menards Partner Access is open. Clicking the Partners icon.")
    try:
        page.get_by_text(re.compile(r"^\s*partners\s*$", re.I)).first.wait_for(state="visible", timeout=20_000)
    except Exception:
        page.wait_for_timeout(1_000)
    try:
        opened = _click_partners_icon(page)
        if opened is not page or not _partner_access_portal(opened):
            return opened
    except Exception as exc:
        _log(f"Partners icon click did not leave Partner Access ({exc}).")
    targets = _partners_targets(page)
    if not targets:
        _dump_debug(page)
        raise RuntimeError("The Partner Access page is open, but the Partners tile was not found.")
    last_error: Exception | None = None
    for target in targets:
        try:
            opened = _follow_click(page, target)
        except Exception as exc:
            last_error = exc
            continue
        if opened is not page or not _partner_access_portal(opened):
            return opened
    _dump_debug(page)
    raise RuntimeError(
        "Clicked the Partners tile on Partner Access, but the Partners site did not open."
    ) from last_error


def _field_visible(page, selector: str) -> bool:
    try:
        box = page.locator(selector)
        return box.count() > 0 and box.first.is_visible()
    except Exception:
        return False


_USERNAME_SELECTOR = "#username, input[name='username']"
_PASSWORD_SELECTOR = "#password, input[name='password'], input[type='password']"


def _login_form_visible(page) -> bool:
    """Username and password, or only password when the account is already chosen."""
    return _field_visible(page, _USERNAME_SELECTOR) or _field_visible(page, _PASSWORD_SELECTOR)


def _fill_menards_sign_on(page, username: str, password: str) -> None:
    password_box = page.locator(_PASSWORD_SELECTOR).first
    password_box.wait_for(state="visible", timeout=30_000)
    # The username box can show up with the password box, or stay hidden
    # when PingOne already has the account chosen.
    for _ in range(6):
        if _field_visible(page, _USERNAME_SELECTOR):
            break
        page.wait_for_timeout(250)
    if _field_visible(page, _USERNAME_SELECTOR):
        page.locator(_USERNAME_SELECTOR).first.fill(username)
        _log("Menards username and password entered.")
    else:
        _log("Menards account is already chosen. Entering the password.")
    password_box.fill(password)
    page.get_by_role("button", name="Sign On").click()
    _log("Menards sign-on submitted.")


def _wait_for_login_or_portal(page) -> None:
    """The login redirect touches /myapps, then opens the username page."""
    for _ in range(40):
        url = page.url.lower()
        if _login_form_visible(page) or "/signon" in url or "greeting.html" in url:
            return
        if _partner_access_portal(page):
            page.wait_for_timeout(2_000)
            url = page.url.lower()
            if _login_form_visible(page) or "/signon" in url or "greeting.html" in url:
                return
            if _partner_access_portal(page):
                return
        page.wait_for_timeout(500)


def _sign_in(page, username: str, password: str):
    page.goto(LOGIN_URL, wait_until="domcontentloaded", timeout=60_000)
    # A saved session skips the form and stays on the Partner Access portal.
    _wait_for_login_or_portal(page)
    if _partner_access_portal(page):
        _log("Menards is already signed in on Partner Access.")
    elif "greeting.html" not in page.url.lower():
        _fill_menards_sign_on(page, username, password)
    deadline_ms = 180_000
    elapsed = 0
    while elapsed < deadline_ms:
        page.wait_for_timeout(1_000)
        elapsed += 1_000
        url = page.url.lower()
        try:
            sign_on = page.get_by_role("button", name="Sign On")
            login_visible = sign_on.count() > 0 and sign_on.first.is_visible()
        except Exception:
            login_visible = "signon" in url or "pingone.com" in url
        if _partner_access_portal(page) or "greeting.html" in url:
            break
        if "signon" not in url and "pingone.com" not in url and not login_visible:
            break
        if elapsed in (15_000, 45_000, 90_000):
            _log("Still on the Menards sign-on page. Finish any extra prompt in the browser.")
    else:
        raise RuntimeError("Menards sign-on did not finish. Check MENARDS_USERNAME and MENARDS_PASSWORD.")
    for _ in range(15):
        if "greeting.html" in page.url.lower() or _partner_access_portal(page):
            break
        page.wait_for_timeout(1_000)
    if _partner_access_portal(page):
        page = _open_partners_app(page)
    for _ in range(20):
        url = page.url.lower()
        if "greeting.html" in url:
            break
        if "partners.menard-inc.com" in url and "login" not in url and "signon" not in url:
            break
        page.wait_for_timeout(1_000)
    if "greeting.html" not in page.url.lower():
        page.goto(GREETING_URL, wait_until="domcontentloaded", timeout=60_000)
    page.wait_for_timeout(800)
    if "greeting.html" not in page.url.lower():
        _dump_debug(page)
        raise RuntimeError(f"Menards signed in but did not open the greeting page ({page.url}).")
    _log(f"Menards greeting page is open ({page.url}).")
    return page


def _open_new_orders(page) -> bool:
    """Open Orders > New Orders. Return True when there is nothing to accept."""
    if "greeting.html" not in page.url.lower():
        page.goto(GREETING_URL, wait_until="domcontentloaded", timeout=60_000)
        page.wait_for_timeout(800)
    opened = False
    for frame in _frames(page):
        menu = frame.get_by_text(re.compile(r"^\s*orders\s*$", re.I))
        try:
            count = menu.count()
        except Exception:
            continue
        target = None
        for index in range(min(count, 6)):
            node = menu.nth(index)
            try:
                if node.is_visible():
                    target = node
                    break
            except Exception:
                continue
        if target is None:
            continue
        try:
            target.hover()
            page.wait_for_timeout(400)
            link = frame.locator("a[href='newOrders.html'], a[href$='/newOrders.html']")
            if link.count() == 0 or not link.first.is_visible():
                target.click(timeout=8_000)
                page.wait_for_timeout(400)
            link.first.click(timeout=8_000)
            opened = True
            break
        except Exception:
            continue
    if not opened:
        _dump_debug(page)
        raise RuntimeError("Could not open Orders > New Orders from the Menards greeting page.")
    page.wait_for_load_state("domcontentloaded")
    try:
        page.get_by_text(re.compile(r"new orders", re.I)).first.wait_for(timeout=20_000)
    except Exception:
        _dump_debug(page)
        raise RuntimeError(f"New Orders did not open ({page.url}).")
    if NO_NEW_ORDERS.lower() in _body_text(page).lower():
        _log("Menards New Orders: there are currently no new orders to accept.")
        return True
    _dump_debug(page)
    _log("Menards New Orders has orders waiting. Stopping here.")
    return False


def _capture_pdfs(page, action, wait_ms: int = 8_000) -> list[bytes]:
    downloads = []
    responses = []

    def on_download(download) -> None:
        downloads.append(download)

    def on_response(response) -> None:
        ctype = (response.headers.get("content-type") or "").lower()
        url = response.url.lower().split("?", 1)[0]
        if "pdf" in ctype or url.endswith(".pdf"):
            responses.append(response)

    page.on("download", on_download)
    page.on("response", on_response)
    try:
        action()
        page.wait_for_timeout(wait_ms)
    finally:
        page.remove_listener("download", on_download)
        page.remove_listener("response", on_response)

    blobs: list[bytes] = []
    seen: set[str] = set()

    def keep(data: bytes) -> None:
        if not data.startswith(b"%PDF"):
            return
        digest = hashlib.sha256(data).hexdigest()
        if digest not in seen:
            seen.add(digest)
            blobs.append(data)

    for download in downloads:
        try:
            keep(Path(download.path()).read_bytes())
        except Exception as exc:
            _log(f"Menards download was not readable: {exc}")
    for response in responses:
        try:
            keep(response.body())
        except Exception:
            continue
    return blobs


def _open_po(page, po: str) -> None:
    for frame in _frames(page):
        loc = frame.get_by_text(po, exact=False)
        try:
            count = loc.count()
        except Exception:
            continue
        for index in range(min(count, 4)):
            node = loc.nth(index)
            try:
                if node.is_visible():
                    node.click(timeout=8_000)
                    page.wait_for_timeout(1_500)
                    return
            except Exception:
                continue
    raise RuntimeError(f"Could not open Menards purchase order {po}.")


def _download_order_files(page) -> list[bytes]:
    collected: list[bytes] = []

    def click_process() -> None:
        if _click(page, re.compile(r"^\s*process\s*$", re.I)):
            _log("Clicked Process.")

    collected.extend(_capture_pdfs(page, click_process, wait_ms=8_000))
    for pattern in (
        re.compile(r"print\s*order|purchase\s*order|packing", re.I),
        re.compile(r"shipping\s*label|print\s*label|^\s*label\s*$", re.I),
        re.compile(r"download|^\s*pdf\s*$", re.I),
    ):
        def click_pattern(current=pattern) -> None:
            _click(page, current)

        collected.extend(_capture_pdfs(page, click_pattern, wait_ms=4_000))
    return collected


def _classify(blobs: list[bytes]) -> tuple[bytes | None, bytes | None]:
    order_pdf = None
    label_pdf = None
    for data in blobs:
        try:
            text = pdf_text(data)
        except Exception:
            text = ""
        if re.search(r"PO#|Purchase Order|Ship To:", text, re.I):
            if order_pdf is None or len(text) > len(pdf_text(order_pdf)):
                order_pdf = data
        elif label_pdf is None:
            label_pdf = data
    return order_pdf, label_pdf


def _load_manifest(date_label: str) -> dict:
    if not MANIFEST_PATH.is_file():
        return {"date": date_label, "orders": []}
    try:
        data = json.loads(MANIFEST_PATH.read_text(encoding="utf-8"))
    except json.JSONDecodeError:
        return {"date": date_label, "orders": []}
    if data.get("date") != date_label:
        return {"date": date_label, "orders": []}
    return data


def _write_manifest(manifest: dict) -> None:
    MANIFEST_PATH.write_text(json.dumps(manifest, indent=2), encoding="utf-8")


def _already_done(manifest: dict, po: str) -> bool:
    for item in manifest.get("orders") or []:
        if str(item.get("po") or "").upper() == po.upper() and item.get("veeqo_order_id"):
            return True
    return False


def process_orders(*, dry_run: bool, headless: bool) -> int:
    _load_env()
    username = (os.environ.get("MENARDS_USERNAME") or "").strip()
    password = (os.environ.get("MENARDS_PASSWORD") or "").strip()
    if not username or not password:
        _log(f"MENARDS_USERNAME and MENARDS_PASSWORD must be set in {ENV_FILE}.")
        return 1

    from playwright.sync_api import sync_playwright

    with sync_playwright() as playwright:
        context = playwright.chromium.launch_persistent_context(
            str(BROWSER_DIR),
            headless=headless,
            accept_downloads=True,
        )
        page = context.pages[0] if context.pages else context.new_page()
        empty = False
        try:
            page = _sign_in(page, username, password)
            empty = _open_new_orders(page)
        finally:
            context.close()

    if dry_run:
        _log("Menards dry run finished.")
    if empty:
        _log("Menards finished.")
        return 0
    _log("Menards finished. New Orders had orders waiting, and those steps are not set up yet.")
    return 1


def _self_test() -> int:
    sample = """
Ship To:
Guest
Doe, Jane
100 Main St
Apt 2
Lodi, CA 95240
Phone:
555-0100
Bill To:
MENARDS.COM
PO# MCOM10000001
1
195.00
Each
195.00
Vendor Part #: EZD21
"""
    order = parse_order_text(sample)
    assert order is not None
    assert order.po == "MCOM10000001"
    assert order.first_name == "Jane" and order.last_name == "Doe"
    assert order.address1 == "100 Main St" and order.address2 == "Apt 2"
    assert order.city == "Lodi" and order.state == "CA" and order.zip_code == "95240"
    assert order.phone == "555-0100"
    assert order.lines[0].sku == "EZD21" and order.lines[0].qty == 1
    assert order.ship_ready()
    packed = """
Ship To: Guest
Doe, Jane
604 Main St
Lodi, WI 95240
Phone: 555-0100
PO# MCOM10000002
2002996 CORNE002 Special Order 1 195.00 Each 195.00
Vendor Part #: EZD21
"""
    packed_order = parse_order_text(packed)
    assert packed_order is not None
    assert packed_order.po == "MCOM10000002"
    assert packed_order.first_name == "Jane" and packed_order.last_name == "Doe"
    assert packed_order.address1 == "604 Main St"
    assert packed_order.city == "Lodi" and packed_order.state == "WI"
    assert packed_order.lines[0].sku == "EZD21" and packed_order.lines[0].qty == 1
    assert packed_order.lines[0].price == 195.0
    print("menards parser ok")
    return 0


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Sign in to Menards and open New Orders.")
    parser.add_argument("--dry-run", action="store_true", help="Sign in and open New Orders, then close.")
    parser.add_argument("--headless", action="store_true", help="Hide the browser.")
    parser.add_argument("--self-test", action="store_true", help="Check the order-PDF parser and exit.")
    args = parser.parse_args(argv)
    if args.self_test:
        return _self_test()
    _load_env()
    headless = args.headless or (os.environ.get("MENARDS_HEADLESS") or os.environ.get("HEADLESS") or "").strip().lower() in {
        "1",
        "true",
        "yes",
    }
    try:
        return process_orders(dry_run=args.dry_run, headless=headless)
    except Exception as exc:
        _log(f"FAILED: {exc}")
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
