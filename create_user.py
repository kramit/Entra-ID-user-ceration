#!/usr/bin/env python3
# create_user.py
#
# Reusable script to create an Entra ID user via Microsoft Graph.
# Auth: App-only (Client Credentials). Set TENANT_ID, CLIENT_ID, CLIENT_SECRET in .env
#
# Usage examples:
#   python create_user.py --upn user1@contoso.onmicrosoft.com
#   python create_user.py --upn alice@contoso.com --display-name "Alice Smith" --nickname alice --password "S0methingLong&Secure!" --usage-location GB
#   python create_user.py --help

import os, sys, json, argparse, string, secrets, requests
from typing import Optional
from dotenv import load_dotenv
import msal

GRAPH = "https://graph.microsoft.com/v1.0"

def gen_password(length: int = 20) -> str:
    # Meets typical complexity: upper/lower/digits/special
    alphabet = string.ascii_letters + string.digits + "!@#$%^&*-_=+?"
    while True:
        pwd = "".join(secrets.choice(alphabet) for _ in range(length))
        # basic complexity checks
        if (any(c.islower() for c in pwd) and any(c.isupper() for c in pwd)
            and any(c.isdigit() for c in pwd) and any(c in "!@#$%^&*-_=+?" for c in pwd)):
            return pwd

def get_token(tenant_id: str, client_id: str, client_secret: str) -> str:
    app = msal.ConfidentialClientApplication(
        client_id=client_id,
        authority=f"https://login.microsoftonline.com/{tenant_id}",
        client_credential=client_secret,
    )
    result = app.acquire_token_for_client(scopes=["https://graph.microsoft.com/.default"])
    if "access_token" not in result:
        raise RuntimeError(f"Token acquisition failed: {result}")
    return result["access_token"]

def create_user(headers: dict, upn: str, display_name: str, nickname: str,
                password: str, force_change: bool) -> dict:
    payload = {
        "accountEnabled": True,
        "displayName": display_name,
        "mailNickname": nickname,
        "userPrincipalName": upn,
        "passwordProfile": {
            "forceChangePasswordNextSignIn": force_change,
            "password": password
        }
    }
    r = requests.post(f"{GRAPH}/users", headers=headers, data=json.dumps(payload))
    if r.status_code not in (200, 201):
        raise RuntimeError(f"Create user failed ({r.status_code}): {r.text}")
    return r.json()

def set_usage_location(headers: dict, user_id: str, usage_location: str) -> None:
    r = requests.patch(
        f"{GRAPH}/users/{user_id}",
        headers=headers,
        data=json.dumps({"usageLocation": usage_location})
    )
    if r.status_code not in (200, 204):
        raise RuntimeError(f"Set usageLocation failed ({r.status_code}): {r.text}")

def parse_args():
    p = argparse.ArgumentParser(description="Create an Entra ID user via Microsoft Graph (app-only).")
    p.add_argument("--upn", required=True, help="User Principal Name, e.g., user1@contoso.onmicrosoft.com")
    p.add_argument("--display-name", help="Display name. Default: inferred from UPN prefix")
    p.add_argument("--nickname", help="Mail nickname (alias). Default: UPN prefix")
    p.add_argument("--password", help="Password to set. If omitted, a secure one is generated and printed.")
    p.add_argument("--no-force-change", action="store_true", help="Do NOT force change password at next sign-in")
    p.add_argument("--usage-location", help='e.g., GB, US. If provided, will be set after creation.')
    p.add_argument("--password-length", type=int, default=20, help="Length for auto-generated password (default 20)")
    return p.parse_args()

def main():
    load_dotenv()
    tenant_id = os.getenv("TENANT_ID")
    client_id = os.getenv("CLIENT_ID")
    client_secret = os.getenv("CLIENT_SECRET")
    if not all([tenant_id, client_id, client_secret]):
        print("Missing TENANT_ID / CLIENT_ID / CLIENT_SECRET in environment (.env).", file=sys.stderr)
        sys.exit(1)

    args = parse_args()
    prefix = args.upn.split("@", 1)[0]
    display_name = args.display_name or prefix
    nickname = args.nickname or prefix
    password = args.password or gen_password(args.password_length)
    force_change = not args.no_force_change

    try:
        token = get_token(tenant_id, client_id, client_secret)
        headers = {"Authorization": f"Bearer {token}", "Content-Type": "application/json"}

        user = create_user(headers, args.upn, display_name, nickname, password, force_change)
        print("\nUser created:")
        print(f"  id:  {user.get('id')}")
        print(f"  upn: {user.get('userPrincipalName')}")
        print(f"  displayName: {user.get('displayName')}")
        print(f"  mailNickname: {user.get('mailNickname')}")

        if args.usage_location:
            set_usage_location(headers, user["id"], args.usage_location)
            print(f"  usageLocation set to: {args.usage_location}")

        if not args.password:
            # Only print the generated password if we created it here
            print(f"\nGenerated password (save securely): {password}")

        print("\nDone.")
    except Exception as e:
        print(f"ERROR: {e}", file=sys.stderr)
        sys.exit(2)

if __name__ == "__main__":
    main()
