"""Send Student Internship Outreach via WhatsApp from a single Excel sheet across profiles.

Setup:
  python -m venv .venv
  # Activate .venv (Windows): .venv\\Scripts\\activate
  # Activate .venv (macOS/Linux): source .venv/bin/activate
  python -m pip install --upgrade pip
  pip install -r requirements.txt
  playwright install chromium

First-time QR login for each profile:
  python students_auto_2.py --setup-profiles

Usage:
  python students_auto_2.py
  python students_auto_2.py --file Master_Leads.xlsx --max-leads 40
  python students_auto_2.py --file Master_Leads.xlsx --sheet Sheet1 --max-leads 60
"""

import argparse
from datetime import datetime, timedelta
import os
import random
import re
import time
from urllib.parse import quote

from openpyxl import load_workbook
from playwright.sync_api import TimeoutError as PlaywrightTimeoutError
from playwright.sync_api import sync_playwright
import requests

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DEFAULT_EXCEL_FILE = "Students_data_split_5.xlsx"
PROFILES_ROOT_DIR = os.path.join(BASE_DIR, ".whatsapp_profiles")

# --- Scaling & Anti-Ban Configuration ---
MESSAGES_PER_PROFILE = 10          # Switch browser profile after this many 'sent' messages
MAX_PER_PROFILE_PER_RUN = 25        # Safety cap per profile in a single execution
SEND_DELAY_RANGE = (1.5, 4.5)       # Random delay (seconds) before pressing Enter
CONTACT_DELAY_RANGE = (12.0, 24.0)  # Random delay (seconds) between contacts
DEFAULT_MAX_LEADS = 10
PAGE_READY_TIMEOUT_MS = 180_000

# Add new team members here as you scale: ("Rep Name", "folder_name")
PROFILES = [
   ("Harshvardhan", "profile_harshvardhan"),
    #("Divyansh", "profile_divyansh"),
    #("Akhilesh", "profile_akhilesh"),
]

GREETING_VARIANTS = [
    "Dear {name},",
    "Hello {name},",
    "Hi {name},",
]

CLOUD_WEBHOOK_URL = (
    "https://script.google.com/macros/s/"
    "AKfycbyIsq-oGX6b8pwaeb8STGKZon5hnT0LRyKgDgy5BwUdl5gKA7Xupr2J29i-GSze3gnP/exec"
)
CLOUD_SECRET_TOKEN = "EDL_SKILLNEX_2026_SECRET"  # Must match SECRET_TOKEN in Code.gs

STUDENT_MESSAGE_BODY = '''{greeting}

We are pleased to inform you that your profile has been shortlisted for a 1-month remote internship opportunity at Exposys Data Labs based on our academic criteria.

Upon completing the initial 1-month period, your performance will be evaluated, and top-performing candidates will advance to the next interview round for extended roles.

Program Highlights:
- Hands-on Project Access & Technical Support
- Resume Building Guidance
- Verified Internship E-Certificate
- Flexible Work-From-Home Schedule

To confirm your slot, a one-time registration fee of ₹1,000 applies.

Apply Online: https://exposysdata.in/registration.php
Application Deadline: {last_date}

If you have any questions regarding the program or registration process, feel free to reply to this email or call us directly.

Warm regards,
Team Exposys Data Labs
Website: www.exposysdata.com | www.exposysdata.in
Contact: +91 77952 07065 / +91 78920 53145'''

INVALID_DIALOG_TEXT = re.compile(
    r"phone number shared via url is invalid|isn't on whatsapp|is not on whatsapp|"
    r"not a valid phone number|invalid phone number",
    re.IGNORECASE,
)


def build_message(student_name, last_date):
    greeting = random.choice(GREETING_VARIANTS).format(name=student_name)
    return STUDENT_MESSAGE_BODY.format(greeting=greeting, last_date=last_date)


def log_to_cloud(rep_name, student_name, phone, status, notes=""):
    if not CLOUD_WEBHOOK_URL or "YOUR_DEPLOYMENT_ID" in CLOUD_WEBHOOK_URL:
        return
    try:
        resp = requests.post(
            CLOUD_WEBHOOK_URL,
            json={
                "token": CLOUD_SECRET_TOKEN,
                "action": "initial_outreach",
                "rep_name": rep_name,
                "student_name": student_name,
                "phone": phone or "",
                "status": status,
                "notes": notes,
            },
            timeout=15,
        )
        resp.raise_for_status()
    except Exception as exc:
        print(f"  --> Cloud log warning ({student_name}): {exc}")


def get_tomorrow_date_str():
    return (datetime.now() + timedelta(days=1)).strftime("%d.%m.%Y")


def format_phone_number(raw_number, default_country_code="+91"):
    if raw_number is None:
        return None
    original = str(raw_number).strip()
    if original.lower() in {"not listed", "none", "nan", ""}:
        return None
    digits = re.sub(r"\D", "", original)
    if len(digits) == 10:
        return f"{default_country_code}{digits}"
    if len(digits) == 11 and digits.startswith("0"):
        return f"{default_country_code}{digits[1:]}"
    if len(digits) >= 11:
        return f"+{digits}"
    return None


def get_column_indices(sheet):
    return {
        str(sheet.cell(row=1, column=col).value).strip().lower(): col
        for col in range(1, sheet.max_column + 1)
        if sheet.cell(row=1, column=col).value is not None
    }


def find_composer(page):
    candidates = page.locator('footer [contenteditable="true"]')
    if candidates.count():
        return candidates.last
    return page.get_by_role("textbox").last


def invalid_number_dialog(page):
    dialogs = page.get_by_role("dialog")
    for index in range(dialogs.count()):
        dialog = dialogs.nth(index)
        try:
            if INVALID_DIALOG_TEXT.search(dialog.inner_text(timeout=500)):
                return dialog
        except PlaywrightTimeoutError:
            continue
    body_text = page.locator("body").inner_text(timeout=1000)
    if INVALID_DIALOG_TEXT.search(body_text):
        return dialogs.last if dialogs.count() else True
    return None


def wait_for_chat_or_invalid(page):
    deadline = time.monotonic() + PAGE_READY_TIMEOUT_MS / 1000
    while time.monotonic() < deadline:
        if invalid_number_dialog(page):
            return False
        try:
            if page.locator('footer [contenteditable="true"]').count() > 0:
                return True
        except Exception:
            pass
        page.wait_for_timeout(500)
    raise TimeoutError(
        "WhatsApp Web did not finish loading. Check internet connection and "
        "make sure WhatsApp is logged in."
    )


def send_one(page, phone, message):
    digits = re.sub(r"\D", "", phone)
    url = f"https://web.whatsapp.com/send?phone={quote(digits)}&text={quote(message)}"
    page.goto(url, wait_until="domcontentloaded")
    if not wait_for_chat_or_invalid(page):
        return "no whatsapp"

    composer = find_composer(page)
    composer.wait_for(state="visible", timeout=30_000)
    composer.fill(message)

    # Random human-like pause before hitting Send
    pre_send_delay = random.uniform(*SEND_DELAY_RANGE)
    print(f"  --> Waiting {pre_send_delay:.2f}s before clicking send...")
    time.sleep(pre_send_delay)

    composer.press("Enter")
    time.sleep(1.0)  # Brief buffer to ensure message dispatches before any tab/browser close
    return "sent"


def safe_save_workbook(wb, excel_path):
    try:
        wb.save(excel_path)
    except PermissionError:
        print(
            f"Warning: Could not save '{excel_path}'. Close the file if it is open "
            "in Excel or paused by cloud sync, then try again."
        )


def resolve_excel_path(excel_filename):
    if os.path.isabs(excel_filename):
        return excel_filename
    return os.path.join(BASE_DIR, excel_filename)


def resolve_target_sheet(wb, requested_sheet=None):
    sheet_names = wb.sheetnames
    if not sheet_names:
        return None
    if requested_sheet:
        if requested_sheet in sheet_names:
            return requested_sheet
        lower_map = {name.lower(): name for name in sheet_names}
        return lower_map.get(requested_sheet.lower())
    # Default to the first sheet in the workbook
    return sheet_names[0]


def launch_profile_context(playwright, profile_folder):
    os.makedirs(PROFILES_ROOT_DIR, exist_ok=True)
    profile_path = os.path.join(PROFILES_ROOT_DIR, profile_folder)
    context = playwright.chromium.launch_persistent_context(
        profile_path,
        headless=False,
        no_viewport=True,
        args=["--start-maximized"],
    )
    page = context.pages[0] if context.pages else context.new_page()
    return context, page


def setup_profiles():
    """Opens each profile sequentially so you can scan the WhatsApp Web QR code."""
    print("=== WhatsApp Multi-Profile QR Setup ===")
    with sync_playwright() as playwright:
        for rep_name, folder_name in PROFILES:
            print(f"\nLaunching profile for [{rep_name}] ({folder_name})...")
            context, page = launch_profile_context(playwright, folder_name)
            try:
                page.goto("https://web.whatsapp.com", wait_until="domcontentloaded")
                input(
                    f"--> Scan QR code for {rep_name} in the browser window, wait for chats to load, "
                    "then press ENTER here to save & move to the next profile..."
                )
            finally:
                context.close()
    print("\nAll profiles configured successfully!")


def process_student_outreach(
    excel_filename=DEFAULT_EXCEL_FILE,
    requested_sheet=None,
    max_leads=DEFAULT_MAX_LEADS,
):
    excel_path = resolve_excel_path(excel_filename)
    if not os.path.exists(excel_path):
        print(f"Error: Spreadsheet '{excel_path}' not found.")
        return

    wb = load_workbook(excel_path)
    sheet_name = resolve_target_sheet(wb, requested_sheet)
    if not sheet_name:
        print(f"Error: Target sheet not found in '{excel_path}'. Available: {wb.sheetnames}")
        wb.close()
        return

    sheet = wb[sheet_name]
    tomorrow_str = get_tomorrow_date_str()
    print(f"Workbook : '{excel_path}'")
    print(f"Sheet    : '{sheet_name}'")
    print(f"Deadline : {tomorrow_str}")
    print(f"Rotation : Switch profile every {MESSAGES_PER_PROFILE} sent message(s)")

    cols = get_column_indices(sheet)
    status_col = cols.get("status")
    response_col = cols.get("response")
    sent_by_col = cols.get("sent by") or cols.get("profile")

    if not status_col:
        status_col = sheet.max_column + 1
        sheet.cell(1, status_col, "Status")
    if not response_col:
        response_col = sheet.max_column + 1
        sheet.cell(1, response_col, "Response")
    if not sent_by_col:
        sent_by_col = sheet.max_column + 1
        sheet.cell(1, sent_by_col, "Sent By")

    name_idx = cols.get("name", 1)
    phone_idx = cols.get("phone number") or cols.get("phone") or cols.get("contact_number", 3)

    total_sent = 0
    profile_idx = 0
    sent_in_current_turn = 0
    sent_per_profile = {rep_name: 0 for rep_name, _ in PROFILES}

    with sync_playwright() as playwright:
        rep_name, folder_name = PROFILES[profile_idx]
        print(f"\n[Profile Switch] Active Sender: {rep_name} ({folder_name})")
        context, page = launch_profile_context(playwright, folder_name)

        try:
            for row in range(2, sheet.max_row + 1):
                if total_sent >= max_leads:
                    break

                # Stop if all profiles have hit their daily safety ceiling
                if all(count >= MAX_PER_PROFILE_PER_RUN for count in sent_per_profile.values()):
                    print("\nAll profiles reached MAX_PER_PROFILE_PER_RUN safety limit. Stopping.")
                    break

                raw_status = sheet.cell(row, status_col).value
                current_status = str(raw_status).strip().lower() if raw_status is not None else ""

                if current_status not in {"", "error"}:
                    continue

                raw_name = sheet.cell(row, name_idx).value
                raw_phone = sheet.cell(row, phone_idx).value

                student_name = str(raw_name).strip() if raw_name else "Aspirant"
                phone = format_phone_number(raw_phone)

                if not phone:
                    sheet.cell(row, status_col, "invalid")
                    sheet.cell(row, response_col, "no")
                    sheet.cell(row, sent_by_col, rep_name)
                    safe_save_workbook(wb, excel_path)
                    log_to_cloud(rep_name, student_name, raw_phone, "invalid", "Invalid phone number")
                    continue

                # Rotate profile if current profile hit MESSAGES_PER_PROFILE or its run cap
                while (
                    sent_in_current_turn >= MESSAGES_PER_PROFILE
                    or sent_per_profile[rep_name] >= MAX_PER_PROFILE_PER_RUN
                ):
                    context.close()
                    profile_idx = (profile_idx + 1) % len(PROFILES)
                    rep_name, folder_name = PROFILES[profile_idx]
                    sent_in_current_turn = 0
                    if sent_per_profile[rep_name] < MAX_PER_PROFILE_PER_RUN:
                        print(f"\n[Profile Switch] Active Sender: {rep_name} ({folder_name})")
                        context, page = launch_profile_context(playwright, folder_name)
                        break

                message = build_message(student_name, tomorrow_str)
                print(
                    f"[{total_sent + 1}/{max_leads}] ({rep_name}) {student_name} ({phone})"
                )

                try:
                    status = send_one(page, phone, message)
                    sheet.cell(row, status_col, status)
                    sheet.cell(row, response_col, "no")
                    sheet.cell(row, sent_by_col, rep_name)
                    log_to_cloud(rep_name, student_name, phone, status)

                    if status == "sent":
                        total_sent += 1
                        sent_in_current_turn += 1
                        sent_per_profile[rep_name] += 1
                        print(
                            f"  --> Sent via {rep_name} "
                            f"(Turn: {sent_in_current_turn}/{MESSAGES_PER_PROFILE}, "
                            f"Total for {rep_name}: {sent_per_profile[rep_name]})"
                        )
                    else:
                        print("  --> Number is not registered on WhatsApp (does not count toward quota)")

                except KeyboardInterrupt:
                    safe_save_workbook(wb, excel_path)
                    print("\nStopped by user. Progress saved.")
                    break
                except Exception as exc:
                    sheet.cell(row, status_col, "error")
                    sheet.cell(row, response_col, "no")
                    sheet.cell(row, sent_by_col, rep_name)
                    log_to_cloud(rep_name, student_name, phone, "error", str(exc)[:150])
                    print(f"  --> Error processing row: {exc} (moving to next record)")
                    continue
                finally:
                    safe_save_workbook(wb, excel_path)

                if total_sent < max_leads:
                    cooldown = random.uniform(*CONTACT_DELAY_RANGE)
                    print(f"  --> Cooldown: {cooldown:.1f}s...")
                    try:
                        time.sleep(cooldown)
                    except KeyboardInterrupt:
                        safe_save_workbook(wb, excel_path)
                        print("\nStopped by user. Progress saved.")
                        break

        finally:
            try:
                context.close()
            except Exception:
                pass
            safe_save_workbook(wb, excel_path)
            wb.close()

    print("\n=== Campaign Summary ===")
    print(f"Total Messages Sent: {total_sent}")
    for name, count in sent_per_profile.items():
        print(f"  - {name}: {count}")


def parse_args():
    parser = argparse.ArgumentParser(
        description="Send Student Internship Outreach via WhatsApp across multiple profiles."
    )
    parser.add_argument(
        "--file",
        default=DEFAULT_EXCEL_FILE,
        help=f"Path to Excel workbook (default: {DEFAULT_EXCEL_FILE})",
    )
    parser.add_argument(
        "--sheet",
        default=None,
        help="Target worksheet name (defaults to the first sheet in the workbook)",
    )
    parser.add_argument(
        "--max-leads",
        type=int,
        default=DEFAULT_MAX_LEADS,
        help=f"Maximum total messages to send per run (default: {DEFAULT_MAX_LEADS})",
    )
    parser.add_argument(
        "--setup-profiles",
        action="store_true",
        help="Open each browser profile sequentially to scan WhatsApp Web QR codes.",
    )
    return parser.parse_args()


if __name__ == "__main__":
    args = parse_args()
    if args.setup_profiles:
        setup_profiles()
    else:
        print("=== Student Internship WhatsApp Outreach (Multi-Profile) ===")
        process_student_outreach(
            excel_filename=args.file,
            requested_sheet=args.sheet,
            max_leads=args.max_leads,
        )