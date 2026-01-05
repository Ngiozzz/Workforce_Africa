# email_extraction.py
"""
Extract sender names and emails from a Microsoft 365 inbox using Microsoft Graph.

Outputs:
- internal_emails.xlsx  -> *@workforceafrica.co
- external_emails.xlsx  -> all other domains

Features:
- Uses .env for Graph credentials
- Handles thousands of emails with pagination
- Removes duplicates
- Shows progress bar with percentage and ETA in terminal
"""

import os
import time
import requests
from dotenv import load_dotenv
from tqdm import tqdm
from collections import defaultdict
from openpyxl import Workbook

# ----------------------------------------------------
# LOAD ENVIRONMENT VARIABLES
# ----------------------------------------------------
load_dotenv()

TENANT_ID = os.getenv("TENANT_ID")
CLIENT_ID = os.getenv("CLIENT_ID")
CLIENT_SECRET = os.getenv("CLIENT_SECRET")
# Mailboxes to scan (DO NOT put in .env)
MAILBOXES = [
    "hr@workforceafrica.co",
    "jobs@workforceafrica.co",
    "recruitment@workforceafrica.co",
    "careers@workforceafrica.co",
    "talent@workforceafrica.co",
]

GRAPH_BASE = "https://graph.microsoft.com/v1.0"

# ----------------------------------------------------
# AUTHENTICATION
# ----------------------------------------------------
def get_access_token():
    data = {
        "client_id": CLIENT_ID,
        "client_secret": CLIENT_SECRET,
        "scope": "https://graph.microsoft.com/.default",
        "grant_type": "client_credentials",
    }
    r = requests.post(AUTH_URL, data=data)
    r.raise_for_status()
    return r.json()["access_token"]

# ----------------------------------------------------
# FETCH EMAILS WITH PAGINATION
# ----------------------------------------------------
def fetch_all_emails(token):
    headers = {
        "Authorization": f"Bearer {token}",
        "Prefer": "odata.maxpagesize=1000"
    }",
        "Prefer": "odata.maxpagesize=1000"
    }

    url = (
        f"{GRAPH_BASE}/users/{USER_EMAIL}/mailFolders/Inbox/messages"
        "?$select=from"
        
    )

    emails = []

    while url:
                time.sleep(0.2)  # propagation / throttling safety
        r = requests.get(url, headers=headers)
        r.raise_for_status()
        data = r.json()

        emails.extend(data.get("value", []))
        url = data.get("@odata.nextLink")

    return emails

# ----------------------------------------------------
# PROCESS & CLASSIFY EMAILS
# ----------------------------------------------------
def process_emails(messages):
    internal = {}
    external = {}

    for msg in messages:
        sender = msg.get("from", {}).get("emailAddress", {})
        name = sender.get("name", "").strip()
        email = sender.get("address", "").lower().strip()

        if not email:
            continue

        record = (name, email)

        if email.endswith("@workforceafrica.co"):
            internal[email] = record
        else:
            external[email] = record

    return internal.values(), external.values()

# ----------------------------------------------------
# SAVE TO EXCEL
# ----------------------------------------------------
def save_to_excel(filename, rows):
    wb = Workbook()
    ws = wb.active
    ws.title = "Emails"

    ws.append(["Name", "Email"])
    for name, email in rows:
        ws.append([name, email])

    wb.save(filename)

# ----------------------------------------------------
# MAIN
# ----------------------------------------------------
def main():
    print("
Authenticating with Microsoft Graph...")
    token = get_access_token()

    headers = {"Authorization": f"Bearer {token}"}

    internal_wb = Workbook()
    external_wb = Workbook()

    # Remove default sheets
    internal_wb.remove(internal_wb.active)
    external_wb.remove(external_wb.active)

    grand_total = 0
    start_time = time.time()

    for mailbox in MAILBOXES:
        print(f"
Scanning inbox → {mailbox} ...")

        url = (
            f"{GRAPH_BASE}/users/{mailbox}/mailFolders/Inbox/messages"
            "?$select=from"
            
        )

        messages = []

        with tqdm(desc=mailbox, unit="emails") as pbar:
            while url:
                time.sleep(0.2)  # propagation / throttling safety
                r = requests.get(url, headers=headers)
                r.raise_for_status()
                data = r.json()

                batch = data.get("value", [])
                messages.extend(batch)
                pbar.update(len(batch))

                url = data.get("@odata.nextLink")

        grand_total += len(messages)

        internal, external = process_emails(messages)

        # INTERNAL SHEET
        ws_int = internal_wb.create_sheet(title=mailbox)
        ws_int.append(["Name", "Email"])
        for name, email in internal:
            ws_int.append([name, email])

        # EXTERNAL SHEET
        ws_ext = external_wb.create_sheet(title=mailbox)
        ws_ext.append(["Name", "Email"])
        for name, email in external:
            ws_ext.append([name, email])

        print(f"  → {len(messages)} emails scanned")
        print(f"    Internal: {len(list(internal))}")
        print(f"    External: {len(list(external))}")

        # Ensure output directory exists
    OUTPUT_DIR = "data"
    os.makedirs(OUTPUT_DIR, exist_ok=True)

    internal_wb.save(f"{OUTPUT_DIR}/internal_emails.xlsx")
    external_wb.save(f"{OUTPUT_DIR}/external_emails.xlsx")

    elapsed = time.time() - start_time

    print("
All mailboxes processed successfully")
    print(f"Total emails scanned: {grand_total}")
    print(f"Time taken: {elapsed:.2f} seconds")


if __name__ == "__main__":

    main()
