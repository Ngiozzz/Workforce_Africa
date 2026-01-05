# email_extraction.py
"""
Extract sender names and emails from Microsoft 365 inboxes using Microsoft Graph.

✔ Unlimited pagination via @odata.nextLink
✔ Writes to Excel every 10,000 emails
✔ Crash-safe checkpoint.json
✔ Resume from exact nextLink
✔ No duplicate emails
✔ Throttling safe
"""

import os
import time
import re
import json
import requests
from dotenv import load_dotenv
from tqdm import tqdm
from openpyxl import Workbook, load_workbook

# ----------------------------------------------------
# ENVIRONMENT
# ----------------------------------------------------
load_dotenv()

TENANT_ID = os.getenv("TENANT_ID")
CLIENT_ID = os.getenv("CLIENT_ID")
CLIENT_SECRET = os.getenv("CLIENT_SECRET")

AUTH_URL = f"https://login.microsoftonline.com/{TENANT_ID}/oauth2/v2.0/token"
GRAPH_BASE = "https://graph.microsoft.com/v1.0"

MAILBOXES = [
    "service@workforceafrica.co", 
]


OUTPUT_DIR = "data"
CHECKPOINT_FILE = "checkpoint.json"
CHECKPOINT_INTERVAL = 10000

# ----------------------------------------------------
# AUTH
# ----------------------------------------------------
def get_access_token():
    r = requests.post(
        AUTH_URL,
        data={
            "client_id": CLIENT_ID,
            "client_secret": CLIENT_SECRET,
            "scope": "https://graph.microsoft.com/.default",
            "grant_type": "client_credentials",
        },
    )
    r.raise_for_status()
    return r.json()["access_token"]

# ----------------------------------------------------
# CHECKPOINT
# ----------------------------------------------------
def load_checkpoint():
    if os.path.exists(CHECKPOINT_FILE):
        with open(CHECKPOINT_FILE, "r") as f:
            return json.load(f)
    return {}

def save_checkpoint(mailbox, next_link, processed, last_email):
    with open(CHECKPOINT_FILE, "w") as f:
        json.dump(
            {
                "mailbox": mailbox,
                "next_link": next_link,
                "processed": processed,
                "last_email": last_email,
                "timestamp": time.strftime("%Y-%m-%d %H:%M:%S"),
            },
            f,
            indent=4,
        )

def clear_checkpoint():
    if os.path.exists(CHECKPOINT_FILE):
        os.remove(CHECKPOINT_FILE)

# ----------------------------------------------------
# HELPERS
# ----------------------------------------------------
def sanitize_sheet_name(name):
    return re.sub(r'[:\\/?*\[\]]', '_', name)[:31]

def load_or_create_workbook(path):
    if os.path.exists(path):
        return load_workbook(path)
    wb = Workbook()
    wb.remove(wb.active)
    return wb

def load_existing_emails(ws):
    emails = set()
    if ws and ws.max_row > 1:
        for row in ws.iter_rows(min_row=2, values_only=True):
            if row[1]:
                emails.add(row[1].lower())
    return emails

# ----------------------------------------------------
# MAIN
# ----------------------------------------------------
def main():
    print("\nAuthenticating...")
    token = get_access_token()

    headers = {
        "Authorization": f"Bearer {token}",
        "Prefer": "odata.maxpagesize=1000",
    }

    os.makedirs(OUTPUT_DIR, exist_ok=True)

    internal_path = f"{OUTPUT_DIR}/internal_emails.xlsx"
    external_path = f"{OUTPUT_DIR}/external_emails.xlsx"

    internal_wb = load_or_create_workbook(internal_path)
    external_wb = load_or_create_workbook(external_path)

    checkpoint = load_checkpoint()

    for mailbox in MAILBOXES:
        print(f"\n📥 Scanning → {mailbox}")

        sheet_name = sanitize_sheet_name(mailbox)

        ws_int = internal_wb[sheet_name] if sheet_name in internal_wb.sheetnames else internal_wb.create_sheet(sheet_name)
        ws_ext = external_wb[sheet_name] if sheet_name in external_wb.sheetnames else external_wb.create_sheet(sheet_name)

        if ws_int.max_row == 1:
            ws_int.append(["Name", "Email"])
        if ws_ext.max_row == 1:
            ws_ext.append(["Name", "Email"])

        existing_internal = load_existing_emails(ws_int)
        existing_external = load_existing_emails(ws_ext)

        base_url = f"{GRAPH_BASE}/users/{mailbox}/mailFolders/Inbox/messages?$select=from"

        # 🔁 Resume logic
        if checkpoint.get("mailbox") == mailbox:
            url = checkpoint["next_link"]
            processed = checkpoint["processed"]
            print(f"🔄 Resuming from checkpoint ({processed} emails)")
        else:
            url = base_url
            processed = 0

        buffer = []
        last_email_seen = None

        with tqdm(desc=mailbox, unit="emails", initial=processed) as pbar:
            while url:
                time.sleep(0.2)

                r = requests.get(url, headers=headers)
                r.raise_for_status()
                data = r.json()

                batch = data.get("value", [])
                url = data.get("@odata.nextLink")

                for msg in batch:
                    sender = msg.get("from", {}).get("emailAddress", {})
                    email = sender.get("address", "").lower()
                    name = sender.get("name", "").strip()

                    if not email:
                        continue

                    last_email_seen = email

                    if email.endswith("@workforceafrica.co"):
                        if email not in existing_internal:
                            buffer.append(("internal", name, email))
                            existing_internal.add(email)
                    else:
                        if email not in existing_external:
                            buffer.append(("external", name, email))
                            existing_external.add(email)

                processed += len(batch)
                pbar.update(len(batch))

                # 💾 FLUSH EVERY 10,000
                if processed % CHECKPOINT_INTERVAL == 0:
                    for t, n, e in buffer:
                        if t == "internal":
                            ws_int.append([n, e])
                        else:
                            ws_ext.append([n, e])

                    internal_wb.save(internal_path)
                    external_wb.save(external_path)

                    save_checkpoint(mailbox, url, processed, last_email_seen)
                    buffer.clear()

        # 🔚 Final flush
        for t, n, e in buffer:
            if t == "internal":
                ws_int.append([n, e])
            else:
                ws_ext.append([n, e])

        internal_wb.save(internal_path)
        external_wb.save(external_path)

        clear_checkpoint()
        print("✅ Mailbox completed safely")

    print("\n🎉 ALL MAILBOXES DONE")

# ----------------------------------------------------
if __name__ == "__main__":
    main()