"""WhatsApp Message Sender + Smart Data Extractor.

Install once:
    pip install playwright openpyxl
    playwright install chromium

Put contacts.xlsx beside this script.  It must contain: Name, Phone, Message.
On the first run, scan the WhatsApp Web QR code in the Chromium window.  The
browser profile in ``whatsapp_playwright_profile`` preserves that login.

Automating WhatsApp may be subject to WhatsApp's terms and anti-spam rules.
Only message people who have consented to receive the communication.
"""

from __future__ import annotations

import json
import random
import re
from datetime import date, datetime
from pathlib import Path
from typing import Any

from openpyxl import Workbook, load_workbook
from playwright.sync_api import BrowserContext, Error, Locator, Page, TimeoutError as PlaywrightTimeoutError, sync_playwright


BASE_DIR = Path(__file__).resolve().parent
INPUT_FILE = BASE_DIR / "contacts.xlsx"
PROFILE_DIR = BASE_DIR / "whatsapp_playwright_profile"
SCREENSHOT_DIR = BASE_DIR / "whatsapp_screenshots"
DEFAULT_MESSAGE = "Hello {name}!"
WAIT_MS = 30_000


def human_pause(page: Page, minimum: float = 2, maximum: float = 5) -> None:
    """A deliberately non-zero pause between real user-like interactions."""
    page.wait_for_timeout(random.randint(int(minimum * 1000), int(maximum * 1000)))


def clean_phone(value: Any) -> str:
    """Turn +91 98765-43210 into the digit-only format required by WhatsApp."""
    return re.sub(r"\D", "", str(value or ""))


def as_text(value: Any) -> str:
    return "" if value is None else str(value).strip()


def read_contacts(path: Path) -> list[dict[str, str]]:
    if not path.exists():
        raise FileNotFoundError(f"Missing input file: {path}")

    workbook = load_workbook(path, read_only=True, data_only=True)
    sheet = workbook.active
    rows = sheet.iter_rows(values_only=True)
    try:
        headers = [as_text(cell).lower() for cell in next(rows)]
    except StopIteration as exc:
        raise ValueError("contacts.xlsx is empty") from exc

    # Message is a per-contact override.  A workbook without this column is
    # valid and uses DEFAULT_MESSAGE for every contact.
    required = {"name", "phone"}
    missing = required - set(headers)
    if missing:
        raise ValueError("contacts.xlsx must contain columns: Name, Phone (Message is optional)")
    positions = {header: index for index, header in enumerate(headers)}

    contacts: list[dict[str, str]] = []
    for row_number, row in enumerate(rows, start=2):
        name = as_text(row[positions["name"]] if positions["name"] < len(row) else "")
        phone = clean_phone(row[positions["phone"]] if positions["phone"] < len(row) else "")
        message_index = positions.get("message")
        template = as_text(row[message_index] if message_index is not None and message_index < len(row) else "")
        if not name and not phone:
            continue
        contacts.append({"row": str(row_number), "name": name, "phone": phone, "template": template})
    return contacts


def first_visible(page: Page, selectors: list[str], timeout: int = 5_000) -> Locator:
    """Return the first visible locator from a set of WhatsApp Web variants."""
    for selector in selectors:
        """locator = page.locator(selector).first"""
        locator = page.locator(f"{selector}:visible").first
        try:
            locator.wait_for(state="visible", timeout=timeout)
            return locator
        except PlaywrightTimeoutError:
            continue
    raise PlaywrightTimeoutError(f"None of these elements became visible: {selectors}")


def wait_for_whatsapp(page: Page) -> None:
    page.goto("https://web.whatsapp.com/", wait_until="domcontentloaded")
    print("If prompted, scan the WhatsApp Web QR code in the opened browser window.")
    # The sidebar/search area exists only after a successful login.
    first_visible(page, ["#side", "[data-testid='chat-list-search']", "[aria-label='Search input textbox']"], WAIT_MS)


def find_message_box(page: Page) -> Locator:
    return first_visible(page, [
        "footer div[contenteditable='true'][role='textbox']",
        "div[contenteditable='true'][data-tab='10']",
        "[aria-label='Type a message']",
    ])


def find_search_box(page: Page) -> Locator:
    return first_visible(page, [
        # WhatsApp changes data-tab values between releases; the search field
        # is typically tab 3 or 4 in current desktop layouts.
        "#side div[contenteditable='true'][data-tab='3']",
        "#side div[contenteditable='true'][data-tab='4']",
        "div[contenteditable='true'][data-tab='3']",
        "div[contenteditable='true'][data-tab='4']",
        "[data-testid='chat-list-search'] div[contenteditable='true']",
        "[data-testid='chat-list-search'] input",
        "input[placeholder*='Search']",
        "[aria-label*='Search'][contenteditable='true']",
        "[aria-label='Search input textbox']",
        "#side div[contenteditable='true'][role='textbox']",
    ])


"""def open_chat_by_search(page: Page, name: str, phone: str) -> str:
    #Search by name first, then the phone number; return the successful query.
    search_box = find_search_box(page)
    for query in (name, phone):
        if not query:
            continue
        search_box.click()
        page.keyboard.press("Control+A")
        page.keyboard.press("Backspace")
        search_box.fill(query)
        human_pause(page)
        # Search results have changed selectors several times, hence the fallbacks.
        result = page.locator("#pane-side [role='listitem'], #pane-side [data-testid='cell-frame-container']").first
        try:
            result.wait_for(state="visible", timeout=8_000)
            result.click()
            find_message_box(page)
            return query
        except PlaywrightTimeoutError:
            continue
    raise LookupError("No WhatsApp chat was found by name or phone number")"""
def open_chat_by_search(page: Page, name: str, phone: str) -> str:
    """Search by name first, then phone number; finally use WhatsApp's direct phone route."""
    for query in (name, phone):
        if not query:
            continue

        try:
            search_box = find_search_box(page)
            search_box.click()
            page.keyboard.press("Control+A")
            page.keyboard.press("Backspace")
            search_box.fill(query)
            human_pause(page)

            result = page.locator(
                "#pane-side [role='listitem'], "
                "#pane-side [data-testid='cell-frame-container']"
            ).first

            result.wait_for(state="visible", timeout=8_000)
            result.click()
            find_message_box(page)
            return query

        except PlaywrightTimeoutError:
            continue

    # Fallback when WhatsApp's chat-list search is hidden or redesigned.
    if phone:
        page.goto(
            f"https://web.whatsapp.com/send?phone={phone}&app_absent=0",
            wait_until="domcontentloaded",
        )

        try:
            find_message_box(page)
            return f"direct-phone:{phone}"
        except PlaywrightTimeoutError as exc:
            raise LookupError(
                "No WhatsApp chat was found by name or phone number"
            ) from exc

    raise LookupError("No WhatsApp chat was found by name or phone number")

"""def send_message(page: Page, message: str) -> None:
    box = find_message_box(page)
    box.click()
    # insert_text handles punctuation and multiline content without exposing it to JS/URL escaping.
    page.keyboard.insert_text(message)
    human_pause(page, 0.4, 1.0)
    page.keyboard.press("Enter")

    # A sent outgoing bubble is the strongest UI confirmation available without an API.
    outgoing = page.locator(".message-out").filter(has_text=message).last
    outgoing.wait_for(state="visible", timeout=12_000)
    # Let WhatsApp render its delivery marker before recording success.
    page.wait_for_timeout(800)"""

def send_message(page: Page, message: str) -> None:
    box = find_message_box(page)
    box.click()
    page.keyboard.insert_text(message)
    human_pause(page, 0.4, 1.0)

    send_button = page.locator(
        "button[aria-label='Send'], button:has(span[data-icon='send']), [data-testid='send']"
    ).last

    try:
        send_button.wait_for(state="visible", timeout=4_000)
        send_button.click()
    except PlaywrightTimeoutError:
        page.keyboard.press("Enter")

    try:
        page.wait_for_function(
            "element => (element.innerText || element.textContent || '').trim() === ''",
            arg=box.element_handle(),
            timeout=12_000,
        )
    except PlaywrightTimeoutError as exc:
        raise PlaywrightTimeoutError(
            "WhatsApp did not clear the message box after Send"
        ) from exc

    page.wait_for_timeout(800)

def extract_last_three_received(page: Page) -> list[str]:
    """Read up to three latest incoming bubbles currently loaded in the open chat."""
    page.wait_for_selector(".message-in", state="attached", timeout=8_000)
    bubbles = page.locator(".message-in")
    count = bubbles.count()
    messages: list[str] = []
    for index in range(max(0, count - 3), count):
        text = bubbles.nth(index).inner_text().strip()
        if text:
            messages.append(text)
    return messages[-3:]


def safe_filename(value: str) -> str:
    return re.sub(r"[^A-Za-z0-9._-]+", "_", value).strip("_") or "contact"


def write_reports(results: list[dict[str, Any]]) -> tuple[Path, Path]:
    stamp = date.today().isoformat()
    json_path = BASE_DIR / f"whatsapp_report_{stamp}.json"
    excel_path = BASE_DIR / f"whatsapp_report_{stamp}.xlsx"
    json_path.write_text(json.dumps(results, indent=2, ensure_ascii=False), encoding="utf-8")

    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "WhatsApp Report"
    headers = ["Name", "Phone", "Message", "Status", "Search Query", "Sent At", "Last 3 Received Messages", "Screenshot", "Error"]
    sheet.append(headers)
    for result in results:
        sheet.append([
            result.get("name", ""), result.get("phone", ""), result.get("message", ""),
            result.get("status", ""), result.get("search_query", ""), result.get("sent_at", ""),
            "\n".join(result.get("last_3_received", [])), result.get("screenshot", ""), result.get("error", ""),
        ])
    sheet.freeze_panes = "A2"
    for column in sheet.columns:
        letter = column[0].column_letter
        sheet.column_dimensions[letter].width = min(max(len(str(cell.value or "")) for cell in column) + 2, 45)
    workbook.save(excel_path)
    return json_path, excel_path


def main() -> None:
    contacts = read_contacts(INPUT_FILE)
    SCREENSHOT_DIR.mkdir(exist_ok=True)
    results: list[dict[str, Any]] = []

    with sync_playwright() as playwright:
        context: BrowserContext = playwright.chromium.launch_persistent_context(
            str(PROFILE_DIR), headless=False, viewport={"width": 1440, "height": 960}
        )
        page = context.pages[0] if context.pages else context.new_page()
        try:
            wait_for_whatsapp(page)
            for contact in contacts:
                result: dict[str, Any] = {
                    "name": contact["name"], "phone": contact["phone"], "status": "failed",
                    "message": "", "search_query": "", "sent_at": "", "last_3_received": [],
                    "screenshot": "", "error": "",
                }
                try:
                    if not contact["phone"]:
                        raise ValueError("Phone is blank or invalid")
                    template = contact["template"] or DEFAULT_MESSAGE
                    result["message"] = template.replace("{name}", contact["name"] or "there")
                    result["search_query"] = open_chat_by_search(page, contact["name"], contact["phone"])
                    human_pause(page)
                    send_message(page, result["message"])
                    result["sent_at"] = datetime.now().astimezone().isoformat(timespec="seconds")
                    result["status"] = "sent"
                    screenshot = SCREENSHOT_DIR / f"{date.today().isoformat()}_{safe_filename(contact['name'] or contact['phone'])}.png"
                    page.screenshot(path=str(screenshot))
                    result["screenshot"] = str(screenshot)
                    try:
                        result["last_3_received"] = extract_last_three_received(page)
                    except PlaywrightTimeoutError:
                        result["last_3_received"] = []
                except (LookupError, ValueError, PlaywrightTimeoutError, Error) as exc:
                    result["error"] = str(exc)
                    print(f"FAILED {contact['name'] or contact['phone']}: {exc}")
                results.append(result)
                human_pause(page)
        finally:
            context.close()

    json_report, excel_report = write_reports(results)
    sent = sum(result["status"] == "sent" for result in results)
    print(f"Finished: {sent}/{len(results)} sent")
    print(f"JSON report: {json_report}")
    print(f"Excel report: {excel_report}")


if __name__ == "__main__":
    main()