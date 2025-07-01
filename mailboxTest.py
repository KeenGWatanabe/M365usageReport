from msal import PublicClientApplication
import requests, pandas as pd
import os, time
from tqdm import tqdm  # For progress bar


print("🚀 Script started")

# Auth setup (unchanged)
client_id = '193b1b22-bf91-4ea0-97c5-a7f695c66680'
tenant_id = '59f078e1-e31b-4c6f-a065-784102e9823d'
authority = f'https://login.microsoftonline.com/{tenant_id}'
scopes = ['User.Read.All', 'Directory.Read.All', 'MailboxSettings.Read']  # Removed Reports.Read.All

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