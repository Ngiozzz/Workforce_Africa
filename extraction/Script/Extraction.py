import os
import json
import time
import logging
import pandas as pd
from datetime import datetime, timedelta
from msal import ConfidentialClientApplication
from dotenv import load_dotenv
from requests import get

# ---------------- CONFIG ----------------
load_dotenv()

CLIENT_ID = os.getenv("CLIENT_ID")
CLIENT_SECRET = os.getenv("CLIENT_SECRET")
TENANT_ID = os.getenv("TENANT_ID")
EMAIL_ADDRESS = os.getenv("ALEX_EMAIL_ACCOUNT")

GRAPH_SCOPE = ["https://graph.microsoft.com/.default"]
GRAPH_URL = "https://graph.microsoft.com/v1.0"

# ---------------- LOGGING ----------------
logging.basicConfig(
    filename="log.txt",
    level=logging.INFO,
    format="%(asctime)s - %(levelname)s - %(message)s"
)

# ---------------- ROOT PATH ----------------
ROOT_FOLDER = "/home/ngiozzz/Desktop/wfa_scripts/Candidate_Data"

# ---------------- CHECKPOINT HANDLING ----------------
CHECKPOINT_FILE = os.path.join(ROOT_FOLDER, "ALEX_checkpoint.json")

def load_checkpoint():
    if os.path.exists(CHECKPOINT_FILE):
        with open(CHECKPOINT_FILE, 'r') as f:
            return json.load(f)
    return {
        "first_email_date": None,
        "latest_processed_email_date": None,
        "current_processing_date": None,
        "next_date_to_process": None,
        "total_emails_in_inbox": 0,
        "total_emails_processed": 0,
        "total_emails_left": 0,
        "processed_emails_for_day": 0,
        "completed": False
    }


def save_checkpoint(data):
    with open(CHECKPOINT_FILE, 'w') as f:
        json.dump(data, f, indent=4)

# ---------------- AUTH ----------------
def get_token():
    app = ConfidentialClientApplication(
        CLIENT_ID, authority=f"https://login.microsoftonline.com/{TENANT_ID}", client_credential=CLIENT_SECRET
    )
    result = app.acquire_token_silent(GRAPH_SCOPE, account=None)
    if not result:
        result = app.acquire_token_for_client(scopes=GRAPH_SCOPE)
    return result['access_token']

# ---------------- MAIN ----------------
def main():
    token = get_token()
    headers = {"Authorization": f"Bearer {token}"}
    checkpoint = load_checkpoint()

    logging.info("Starting email extraction process...")

    # Fetch inbox stats
    inbox_url = f"{GRAPH_URL}/users/{EMAIL_ADDRESS}/mailFolders/inbox/messages?$count=true"
    inbox_data = get(inbox_url, headers=headers).json()
    checkpoint['total_emails_in_inbox'] = inbox_data.get('@odata.count', 0)

    current_date = checkpoint['current_processing_date']
    if not current_date:
        # Fetch first ever email
        url = f"{GRAPH_URL}/users/{EMAIL_ADDRESS}/messages?$orderby=receivedDateTime asc&$top=1"
        first_mail = get(url, headers=headers).json()
        first_date = first_mail['value'][0]['receivedDateTime'][:10]
        checkpoint['first_email_date'] = first_date
        checkpoint['current_processing_date'] = first_date
        checkpoint['next_date_to_process'] = first_date

    current_date = datetime.strptime(checkpoint['current_processing_date'], "%Y-%m-%d").date()
    next_date = current_date + timedelta(days=1)

    logging.info(f"Processing emails for date: {current_date}")

    query = f"$filter=receivedDateTime ge {current_date}T00:00:00Z and receivedDateTime lt {next_date}T00:00:00Z"
    url = f"{GRAPH_URL}/users/{EMAIL_ADDRESS}/messages?{query}&$top=100"
    messages = get(url, headers=headers).json().get('value', [])

    os.makedirs(os.path.join(ROOT_FOLDER, "data"), exist_ok=True)
    csv_file = os.path.join(ROOT_FOLDER, "data", "ALEX_email_records.csv")

    existing_data = pd.read_csv(csv_file) if os.path.exists(csv_file) else pd.DataFrame(columns=['Name', 'Email Address', 'Subject', 'Attachment Name'])

    processed_today = 0
    for msg in messages:
        sender = msg.get('from', {}).get('emailAddress', {}).get('address', '')
        name = msg.get('from', {}).get('emailAddress', {}).get('name', '')
        subject = msg.get('subject', '').replace('\n', ' ').replace('\r', ' ')
        msg_id = msg['id']

        # Get attachments
        attachments_url = f"{GRAPH_URL}/users/{EMAIL_ADDRESS}/messages/{msg_id}/attachments"
        attachments = get(attachments_url, headers=headers).json().get('value', [])

        for att in attachments:
            if not any(ext in att['name'].lower() for ext in ['.pdf', '.docx']):
                continue

            file_name = att['name']
            attachments_root = os.path.join(ROOT_FOLDER, "ALEX_attachments")
            year_folder = os.path.join(attachments_root, str(current_date.year))
            month_folder = os.path.join(year_folder, f"{current_date.month:02d}")
            day_folder = os.path.join(month_folder, f"{current_date.day:02d}")
            os.makedirs(day_folder, exist_ok=True)

            save_path = os.path.join(day_folder, file_name)

            if os.path.exists(save_path):
                logging.info(f"Duplicate found, skipping {file_name}")
                continue

            with open(save_path, 'wb') as f:
                f.write(bytes(att['contentBytes'], 'utf-8'))

            if not ((existing_data['Email Address'] == sender) & (existing_data['Attachment Name'] == file_name)).any():
                existing_data.loc[len(existing_data)] = [name, sender, subject, file_name]

            processed_today += 1

    existing_data.to_csv(csv_file, index=False)

    checkpoint['processed_emails_for_day'] = processed_today
    checkpoint['total_emails_processed'] += processed_today
    checkpoint['latest_processed_email_date'] = str(current_date)
    checkpoint['current_processing_date'] = str(next_date)
    checkpoint['next_date_to_process'] = str(next_date + timedelta(days=1))

    if checkpoint['total_emails_processed'] >= checkpoint['total_emails_in_inbox']:
        checkpoint['completed'] = True

    checkpoint['total_emails_left'] = max(0, checkpoint['total_emails_in_inbox'] - checkpoint['total_emails_processed'])

    save_checkpoint(checkpoint)
    logging.info(f"Finished processing {processed_today} emails for {current_date}.")


if __name__ == '__main__':
    main()