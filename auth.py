import os
from msal import PublicClientApplication  # For delegated interactive flow
from dotenv import load_dotenv
import requests

# Load env vars
load_dotenv()

# Config from .env (no secret needed for delegated public flow)
CLIENT_ID = os.getenv("CLIENT_ID")
TENANT_ID = os.getenv("TENANT_ID")
USER_EMAIL = os.getenv("USER_EMAIL")
AUTHORITY = f"https://login.microsoftonline.com/{TENANT_ID}"
SCOPES = ["https://graph.microsoft.com/Mail.Read"]  # Matches delegated permission

def get_access_token():
    """
    Acquire token using interactive auth (browser popup for login/consent, fixed port for Codespace).
    Caches token for reuse.
    """
    app = PublicClientApplication(
        CLIENT_ID,
        authority=AUTHORITY
    )
    
    # Try silent acquisition first (from cache)
    accounts = app.get_accounts()
    if accounts:
        result = app.acquire_token_silent(SCOPES, account=accounts[0])
        if result and "access_token" in result:
            return result['access_token']
    
    # Interactive flow: Opens browser, uses fixed port 8080 for redirect
    result = app.acquire_token_interactive(
        SCOPES,
        login_hint=USER_EMAIL,  # Pre-fills your email
        port=8080  # Fixed port for Codespace forwarding
    )
    if "access_token" in result:
        return result['access_token']
    else:
        raise Exception(f"Auth failed: {result.get('error_description', 'Unknown error')}")
    
    return None

def test_graph_api(token):
    """
    Test token with a simple GET /me call to Microsoft Graph.
    """
    headers = {
        "Authorization": f"Bearer {token}",
        "Content-Type": "application/json"
    }
    response = requests.get("https://graph.microsoft.com/v1.0/me", headers=headers)
    
    if response.status_code == 200:
        user_data = response.json()
        print("✅ API Connectivity Test Passed!")
        print(f"User: {user_data.get('displayName', 'N/A')} ({user_data.get('mail', 'N/A')})")
        print(f"Full response preview: {str(user_data)[:200]}...")
    else:
        print(f"❌ API Test Failed: {response.status_code} - {response.text}")

if __name__ == "__main__":
    try:
        token = get_access_token()
        if token:
            print("✅ Token acquired successfully!")
            test_graph_api(token)
        else:
            print("❌ No token obtained.")
    except Exception as e:
        print(f"❌ Error: {e}")