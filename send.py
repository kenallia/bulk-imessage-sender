#!/usr/bin/env python3
"""Send a single iMessage to all contacts in an Excel sheet."""

import subprocess
import sys
import time
import re

try:
    import openpyxl
except ImportError:
    print("Missing dependency: run  pip install openpyxl  then retry.")
    sys.exit(1)


def normalize_phone(raw: str) -> str | None:
    """Return E.164-ish US number (+1XXXXXXXXXX) or None if unparseable."""
    digits = re.sub(r"\D", "", str(raw))
    if len(digits) == 10:
        digits = "1" + digits
    if len(digits) == 11 and digits.startswith("1"):
        return "+" + digits
    return None


def load_contacts(path: str) -> list[tuple[str, str]]:
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    ws = wb.active

    headers = [str(c.value).strip().lower() if c.value else "" for c in next(ws.iter_rows(min_row=1, max_row=1))]

    name_col = next((i for i, h in enumerate(headers) if "name" in h), None)
    phone_col = next((i for i, h in enumerate(headers) if any(k in h for k in ("phone", "number", "mobile", "cell"))), None)

    if name_col is None or phone_col is None:
        print(f"Could not find Name/Phone columns. Headers found: {headers}")
        sys.exit(1)

    contacts = []
    for row in ws.iter_rows(min_row=2, values_only=True):
        name = str(row[name_col]).strip() if row[name_col] else ""
        phone_raw = row[phone_col]
        if not phone_raw:
            continue
        phone = normalize_phone(phone_raw)
        if phone:
            contacts.append((name, phone))
        else:
            print(f"  [SKIP] Could not parse phone for {name!r}: {phone_raw!r}")

    wb.close()
    return contacts


def send_imessage(phone: str, message: str) -> str | None:
    """Send via Messages.app. Returns error string or None on success."""
    escaped = message.replace("\\", "\\\\").replace('"', '\\"')
    script = f"""
tell application "Messages"
    set targetService to 1st service whose service type = iMessage
    set targetBuddy to buddy "{phone}" of targetService
    send "{escaped}" to targetBuddy
end tell
"""
    result = subprocess.run(["osascript", "-e", script], capture_output=True, text=True)
    if result.returncode != 0:
        return result.stderr.strip() or "unknown error"
    return None


def main():
    if len(sys.argv) < 2:
        path = input("Excel file path: ").strip().strip("'\"")
    else:
        path = sys.argv[1].strip("'\"")

    print(f"\nLoading contacts from: {path}")
    contacts = load_contacts(path)

    if not contacts:
        print("No valid contacts found.")
        sys.exit(1)

    print(f"\nFound {len(contacts)} contacts.")
    print("First few:")
    for name, phone in contacts[:5]:
        print(f"  {name} ({phone})")
    if len(contacts) > 5:
        print(f"  ... and {len(contacts) - 5} more")

    print("\nPaste your message below (press Enter twice when done):")
    lines = []
    while True:
        line = input()
        if line == "" and lines and lines[-1] == "":
            break
        lines.append(line)
    message = "\n".join(lines).rstrip()

    if not message:
        print("No message entered. Exiting.")
        sys.exit(1)

    print(f"\n--- MESSAGE PREVIEW ---\n{message}\n-----------------------")
    confirm = input(f"\nSend this to all {len(contacts)} contacts? Type YES to confirm: ").strip()
    if confirm != "YES":
        print("Aborted.")
        sys.exit(0)

    print("\nSending... (Messages.app must be open and signed in)\n")
    ok = 0
    fail = 0
    for name, phone in contacts:
        err = send_imessage(phone, message)
        if err:
            print(f"  [FAIL] {name} ({phone}) -- {err}")
            fail += 1
        else:
            print(f"  [OK]   {name} ({phone})")
            ok += 1
        time.sleep(1)

    print(f"\nDone. {ok} sent, {fail} failed.")


if __name__ == "__main__":
    main()
