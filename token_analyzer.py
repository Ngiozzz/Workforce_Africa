import os
import base64
import json
from dotenv import load_dotenv
from azure.identity import ClientSecretCredential
from pathlib import Path

# Load .env from same directory as script
env_path = Path(__file__).parent / ".env"
load_dotenv(dotenv_path=env_path)

TENANT_ID = os.getenv("TENANT_ID")
CLIENT_ID = os.getenv("CLIENT_ID")
CLIENT_SECRET = os.getenv("CLIENT_SECRET")

def decode_jwt(token):
    """Decode header & payload without validating signature."""
    try:
        header, payload, _ = token.split('.')
        decode = lambda b: json.loads(base64.urlsafe_b64decode(b + "===").decode("utf-8"))
        return decode(header), decode(payload)
    except Exception as e:
        return None, None

def main():
    print("===== TOKEN ANALYZER =====")

    print("TENANT_ID:", TENANT_ID)
    print("CLIENT_ID:", CLIENT_ID)
    print("CLIENT_SECRET:", "(hidden)")

    if not TENANT_ID or not CLIENT_ID or not CLIENT_SECRET:
        print("\nERROR: Missing environment variables. Check your .env file.")
        return

    try:
        print("\nRequesting access token...")
        credential = ClientSecretCredential(
            tenant_id=TENANT_ID,
            client_id=CLIENT_ID,
            client_secret=CLIENT_SECRET
        )

        token = credential.get_token("https://graph.microsoft.com/.default").token

        print("\nSUCCESS: Token was issued!")
        print("\nRaw Access Token (first 200 chars):")
        print(token[:200] + "...\n")

        header, payload = decode_jwt(token)
        if header:
            print("===== DECODED HEADER =====")
            print(json.dumps(header, indent=4))
        if payload:
            print("\n===== DECODED PAYLOAD =====")
            print(json.dumps(payload, indent=4))

        print("\n===== TOKEN STATUS =====")
        print("Issuer (iss):", payload.get("iss"))
        print("Audience (aud):", payload.get("aud"))
        print("App ID:", payload.get("appid"))
        print("Tenant ID:", payload.get("tid"))
        print("Expires:", payload.get("exp"))

    except Exception as e:
        print("\nERROR: Could not get token.")
        print(str(e))

if __name__ == "__main__":
    main()