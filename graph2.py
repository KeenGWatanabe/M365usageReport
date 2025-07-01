from msal import PublicClientApplication
import requests, pandas as pd
import os, time
import csv
from io import StringIO

print("🚀 Script started")

client_id = '193b1b22-bf91-4ea0-97c5-a7f695c66680'
tenant_id = '59f078e1-e31b-4c6f-a065-784102e9823d'
authority = f'https://login.microsoftonline.com/{tenant_id}'
scopes = ['User.Read.All', 'Directory.Read.All', 'Reports.Read.All']

app = PublicClientApplication(client_id, authority=authority)
flow = app.initiate_device_flow(scopes=scopes)

if 'user_code' not in flow:
    raise ValueError("Device code flow failed")

print(f"\n👉 Visit {flow['verification_uri']} and enter code: {flow['user_code']}")
result = app.acquire_token_by_device_flow(flow)

if 'access_token' in result:
    print("✅ Authenticated successfully")
    headers = {'Authorization': f"Bearer {result['access_token']}"}
    
    # Get users (with pagination)
    users = []
    url = "https://graph.microsoft.com/v1.0/users?$select=displayName,userPrincipalName,assignedLicenses"
    while url:
        response = requests.get(url, headers=headers).json()
        users.extend(response.get('value', []))
        url = response.get('@odata.nextLink')

    print(f"👥 Total users fetched: {len(users)}")

    # Optional: get license SKU names
    sku_map = {}
    sku_resp = requests.get("https://graph.microsoft.com/v1.0/subscribedSkus", headers=headers).json()
    for sku in sku_resp.get('value', []):
        sku_map[sku['skuId']] = sku['skuPartNumber']

    report = []
    # 📥 Get mailbox usage report (runs once, outside loop)
    mailbox_dict = {}
    try: 
        detail_url = "https://graph.microsoft.com/beta/reports/getMailboxUsageDetail(period='D365')" 
        response = requests.get(detail_url, headers=headers)
        response.raise_for_status()  # Ensure we raise an error for bad responses
        
        csv_data = response.text
        reader = csv.DictReader(StringIO(csv_data))
        
        mailbox_dict = {
            row.get('User Principal Name', '').strip().lower(): row.get('Storage Used (Byte)', '0').strip()
            for row in reader
            if row.get('User Principal Name') and row.get('Storage Used (Byte)')
        }
        print(f"📦 Parsed mailbox usage for {len(mailbox_dict)} users")
    except Exception as e:
        print(f"❌ Failed to fetch or parse mailbox data: {str(e)}")
        mailbox_dict = {}
    
    # Updated parse function to convert bytes to MB    
    def parse_mailbox_size(value):
      try:
          bytes_value = float(value)
          return bytes_value / (1024 * 1024)  # Convert bytes to MB
      except (TypeError, ValueError):
          return None

    for user in users:
        upn = user.get('userPrincipalName')
        display = user.get('displayName')
        sku_ids = [l['skuId'] for l in user.get('assignedLicenses', [])]
        license_names = [sku_map.get(s, s) for s in sku_ids]
        mailbox_size = parse_mailbox_size(mailbox_dict.get(upn.lower(), "N/A"))
        
        report.append({
            "DisplayName": display,
            "UserPrincipal": upn,
            "Licenses": ", ".join(license_names),
            "MailboxSizeMB": mailbox_size
        })
    # Generate 4 random bytes and convert to hex (8 hex characters)
    random_suffix = os.urandom(4).hex()

    df = pd.DataFrame(report)
    output_path = os.path.join(os.getcwd(), f"m365_users_detailed_{random_suffix}.csv")
    try:
      df.to_csv(output_path, index=False)
      print(f"📄 Report saved to: {output_path}")
    except PermissionError as e:
        print(f"❌ Permission denied when writing CSV: {e}")
else:
    print("❌ Authentication failed")
