#!/usr/bin/env python3
"""
One-time setup script: authenticates with Gmail via OAuth2 and prints
the token JSON to store as the GMAIL_TOKEN_JSON GitHub secret.

Run locally ONCE before deploying the automation:
    pip install google-auth-oauthlib google-auth-httplib2 google-api-python-client
    python src/setup_gmail_token.py --credentials /path/to/client_secret.json
"""

import argparse
import json
import sys

from google_auth_oauthlib.flow import InstalledAppFlow
from google.oauth2.credentials import Credentials

SCOPES = [
    "https://www.googleapis.com/auth/gmail.readonly",
    "https://www.googleapis.com/auth/gmail.compose",
]


def main():
    parser = argparse.ArgumentParser(description="Generate Gmail OAuth token JSON.")
    parser.add_argument(
        "--credentials",
        required=True,
        help="Path to client_secret.json downloaded from Google Cloud Console.",
    )
    args = parser.parse_args()

    flow = InstalledAppFlow.from_client_secrets_file(args.credentials, SCOPES)
    creds = flow.run_local_server(port=0)

    token_data = {
        "token": creds.token,
        "refresh_token": creds.refresh_token,
        "token_uri": creds.token_uri,
        "client_id": creds.client_id,
        "client_secret": creds.client_secret,
        "scopes": list(creds.scopes),
    }

    print("\n=== GMAIL_TOKEN_JSON (copy this as a GitHub secret) ===\n")
    print(json.dumps(token_data, indent=2))
    print("\n=== END TOKEN ===\n")
    print("Store this JSON as the secret: GMAIL_TOKEN_JSON")


if __name__ == "__main__":
    main()
