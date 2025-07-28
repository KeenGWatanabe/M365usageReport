from msal import PublicClientApplication
import requests, pandas as pd
import os, time
from tqdm import tqdm  # For progress bar


print("🚀 Script started")

# Auth setup (unchanged)
client_id = os.getenv('CLIENT_ID')
tenant_id = os.getenv('TENANT_ID')
authority = f"{os.getenv('AUTHORITY')}/{tenant_id}"
scopes = os.getenv('SCOPES').split()  

app = PublicClientApplication(client_id, authority=authority)
flow = app.initiate_device_flow(scopes=scopes)

if 'user_code' not in flow:
    raise ValueError("Device code flow failed")

print(f"\n👉 Visit {flow['verification_uri']} and enter code: {flow['user_code']}")
result = app.acquire_token_by_device_flow(flow)

if 'access_token' in result:
    print("✅ Authenticated successfully")
    headers = {'Authorization': f"Bearer {result['access_token']}"}

test_user = "rogergoh@sasco.org.sg"
test_response = requests.get(
    f"https://graph.microsoft.com/v1.0/users/{test_user}/mailboxSettings",
    headers=headers
)
print(test_response.json())