import json
import os
import time
from dotenv import load_dotenv
import msal
import requests
from openpyxl import Workbook, load_workbook

load_dotenv()

# Load Graph credentials
CLIENT_ID = os.getenv("CLIENT_ID")
TENANT_ID = os.getenv("TENANT_ID")
CLIENT_SECRET = os.getenv("CLIENT_SECRET")
MAILBOX = os.getenv("TECH_EMAIL_ACCOUNT")  # the email address to read

AUTHORITY = f"https://login.microsoftonline.com/{TENANT_ID}"
SCOPE = ["https://graph.microsoft.com/.default"]
GRAPH_URL = f"https://graph.microsoft.com/v1.0/users/{MAILBOX}/messages"


# -------------------------------
# Load and Save Checkpoint
# -------------------------------
def load_checkpoint():
    if not os.path.exists("checkpoint.json"):
        return {"lastProcessedId": None}
    try:
        with open("checkpoint.json", "r") as f:
            return json.load(f)
    except json.JSONDecodeError:
        return {"lastProcessedId": None}


def save_checkpoint(email_id):
    with open("checkpoint.json", "w") as f:
        json.dump({"lastProcessedId": email_id}, f, indent=4)


# -------------------------------
# Excel File Handler
# -------------------------------
def save_to_excel(rows):
    file_path = "data/emails.xlsx"

    if not os.path.exists("data"):
        os.makedirs("data")

    if not os.path.exists(file_path):
        wb = Workbook()
        ws = wb.active
        ws.title = "Emails"
        ws.append(["Name", "Email Address", "Subject"])
        wb.save(file_path)

    wb = load_workbook(file_path)
    ws = wb["Emails"]

    for row in rows:
        ws.append(row)

    wb.save(file_path)


# -------------------------------
# Microsoft Graph Auth
# -------------------------------
def get_access_token():
    print("[AUTH] Checking credentials...")
    app = msal.ConfidentialClientApplication(
        CLIENT_ID,
        authority=AUTHORITY,
        client_credential=CLIENT_SECRET
    )

    token = app.acquire_token_silent(SCOPE, account=None)
    if not token:
        token = app.acquire_token_for_client(scopes=SCOPE)

    if token.get("access_token"):
        print("[AUTH] Accepted ✅\n")
    else:
        print("[AUTH] Failed ❌")
        raise Exception("Authentication failed!")

    return token.get("access_token")


# -------------------------------
# Fetch All Emails with Pagination
# -------------------------------
def fetch_all_emails(token):
    headers = {"Authorization": f"Bearer {token}"}
    url = GRAPH_URL
    all_messages = []
    page = 1

    while url:
        print(f"[FETCH] Fetching page {page}...")
        response = requests.get(url, headers=headers)
        data = response.json()

        # Check for errors
        if "error" in data:
            raise Exception(f"Graph API error: {data['error']}")

        messages = data.get("value", [])
        all_messages.extend(messages)

        url = data.get("@odata.nextLink")  # Next page URL, or None if last page
        page += 1

    print(f"[FETCH] Total {len(all_messages)} emails fetched.\n")
    return all_messages


# -------------------------------
# Main Email Fetching Function
# -------------------------------
def fetch_emails():
    print("🚀 Starting email processing...\n")
    time.sleep(0.5)

    checkpoint = load_checkpoint()
    last_processed_id = checkpoint.get("lastProcessedId")

    token = get_access_token()
    messages = fetch_all_emails(token)

    new_rows = []
    new_last_id = None

    for i, msg in enumerate(messages, start=1):
        msg_id = msg.get("id")

        if msg_id == last_processed_id:
            break

        if new_last_id is None:
            new_last_id = msg_id

        sender = msg.get("from", {}).get("emailAddress", {})
        name = sender.get("name", "")
        email = sender.get("address", "")
        subject = msg.get("subject", "")

        new_rows.append([name, email, subject])

        # Show progress every 10 emails
        if i % 10 == 0 or i == len(messages):
            print(f"[PROCESS] Processed {i} emails...")

    if new_rows:
        save_to_excel(new_rows)
        save_checkpoint(new_last_id)
        print("\n✅ Finished processing emails.")
        print(f"[SUMMARY] {len(new_rows)} new emails added to Excel.")
        print(f"[CHECKPOINT] Updated checkpoint.json with last email ID: {new_last_id}")
    else:
        print("\n⚠️ No new emails found. Nothing to process.")


if __name__ == "__main__":
    fetch_emails()
