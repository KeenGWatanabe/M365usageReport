from msal import PublicClientApplication
import requests, pandas as pd
import os, time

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

    for user in users:
        upn = user.get('userPrincipalName')
        display = user.get('displayName')
        sku_ids = [l['skuId'] for l in user.get('assignedLicenses', [])]
        license_names = [sku_map.get(s, s) for s in sku_ids]

        # Mailbox size from reports API (per-user detail not always available)
        mailbox_size = "N/A"
        try:
            detail_url = f"https://graph.microsoft.com/v1.0/reports/getMailboxUsageDetail(period='D7')"
            # Warning: returns CSV, not JSON!
            csv_data = requests.get(detail_url, headers=headers).text
            for line in csv_data.splitlines():
                if upn and upn.lower() in line.lower():
                    mailbox_size = line.split(",")[2]  # Adjust index if format changes
                    break
        except Exception as e:
            mailbox_size = f"Error: {e}"

        report.append({
            "DisplayName": display,
            "UserPrincipal": upn,
            "Licenses": ", ".join(license_names),
            "MailboxSizeMB": mailbox_size
        })

    df = pd.DataFrame(report)
    output_path = os.path.join(os.getcwd(), "m365_users_detailed.csv")
    df.to_csv(output_path, index=False)
    print(f"📄 Report saved to: {output_path}")
else:
    print("❌ Authentication failed")
