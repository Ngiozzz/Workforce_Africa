import os
import openpyxl
from dotenv import load_dotenv
from msgraph.core import GraphClient
from azure.identity import ClientSecretCredential

# ----------------------------------------------------
# LOAD ENVIRONMENT VARIABLES
# ----------------------------------------------------
load_dotenv()

TENANT_ID = os.getenv("TENANT_ID")
CLIENT_ID = os.getenv("CLIENT_ID")
CLIENT_SECRET = os.getenv("CLIENT_SECRET")
DOMAIN = "@workforceafrica.co"

MAILBOXES = [
    "alexander@workforceafrica.co",
    "a.makwinja@workforceafrica.co",
    "daniel.libese@workforceafrica.co",
    "justin.m@workforceafrica.co",
    "s.nduati@workforceafrica.co"
]

# ----------------------------------------------------
# AUTHENTICATE USING SDK (NO REQUESTS)
# ----------------------------------------------------
credential = ClientSecretCredential(
    tenant_id=TENANT_ID,
    client_id=CLIENT_ID,
    client_secret=CLIENT_SECRET
)

client = GraphClient(credential=credential)

# ----------------------------------------------------
# EXTRACT EMAILS
# ----------------------------------------------------
def extract_data():
    seen_internal = set()
    seen_external = set()
    internal_by_mailbox = {}
    external_by_mailbox = {}

    for mailbox in MAILBOXES:
        print(f"\nScanning inbox → {mailbox} ...")

        internal_by_mailbox[mailbox] = []
        external_by_mailbox[mailbox] = []

        # Pagination
        messages = client.get(
            f"/users/{mailbox}/mailFolders/Inbox/messages?$top=50",
            headers={"Prefer": 'outlook.body-content-type="text"'}
        ).json()

        all_msgs = []
        while True:
            all_msgs.extend(messages.get("value", []))
            next_link = messages.get("@odata.nextLink")
            if not next_link:
                break
            messages = client.get(next_link, headers={"Prefer": 'outlook.body-content-type="text"'}).json()

        count_internal = 0
        count_external = 0

        for msg in all_msgs:
            sender = msg.get("from", {}).get("emailAddress", {})
            name = sender.get("name", "")
            email = sender.get("address", "")
            if not email:
                continue

            entry = {"name": name, "email": email}
            if email.endswith(DOMAIN):
                if email not in seen_internal:
                    internal_by_mailbox[mailbox].append(entry)
                    seen_internal.add(email)
                    count_internal += 1
            else:
                if email not in seen_external:
                    external_by_mailbox[mailbox].append(entry)
                    seen_external.add(email)
                    count_external += 1

        print(f"→ {count_internal} saved to internal")
        print(f"→ {count_external} saved to external")
        print(f"Done → {len(all_msgs)} total emails scanned")

    return internal_by_mailbox, external_by_mailbox

# ----------------------------------------------------
# WRITE WORKBOOKS
# ----------------------------------------------------
def write_workbook(filename, data_by_mailbox):
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    for mailbox, rows in data_by_mailbox.items():
        sheet_name = mailbox[:31]  # Excel sheet name limit
        ws = wb.create_sheet(sheet_name)
        ws.append(["Name", "Email"])
        for row in rows:
            ws.append([row["name"], row["email"]])

    os.makedirs("output", exist_ok=True)
    wb.save(f"output/{filename}")

# ----------------------------------------------------
# RUN
# ----------------------------------------------------
internal, external = extract_data()
write_workbook("internal.xlsx", internal)
write_workbook("external.xlsx", external)

print("\n✔️ DONE! Files saved in /output/")
