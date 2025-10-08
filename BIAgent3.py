import msal
import requests
import json
import pandas as pd

# --- Configuration ---
# Paste your credentials from Azure AD App Registration
CLIENT_ID = "94edfdfe-cf72-4c31-8fd6-ae769d359304"
CLIENT_SECRET = "6Jp8Q~k_mcwAUZKR.oemBj13iYM9XDNhfAJ-dahW"
TENANT_ID = "ba9fafbe-bc1d-447e-b9ff-e1a2aabc2808"

# The workspace ID you want to access
# You can get this from the URL when viewing the workspace in Power BI
# e.g., https://app.powerbi.com/groups/xxxxxxxx-xxxx-xxxx-xxxx-xxxxxxxxxxxx/
WORKSPACE_ID = "fb6b398e-1b59-4df7-b99b-31e7ce0d4f23"

# --- Step 1: Authenticate and Get Access Token ---
authority_url = f"https://login.microsoftonline.com/{TENANT_ID}"
scope = ["https://analysis.windows.net/powerbi/api/.default"]

# Create a confidential client application
app = msal.ConfidentialClientApplication(
    client_id=CLIENT_ID,
    authority=authority_url,
    client_credential=CLIENT_SECRET
)

# Acquire a token
result = app.acquire_token_for_client(scopes=scope)

if "access_token" not in result:
    print("Failed to acquire token:")
    print(result.get("error"))
    print(result.get("error_description"))
    exit()

access_token = result['access_token']
headers = {
    'Authorization': f'Bearer {access_token}',
    'Content-Type': 'application/json'
}

print("✅ Successfully authenticated and got access token.")

# --- Step 2: Get Metadata (e.g., list of reports) ---
reports_url = f"https://api.powerbi.com/v1.0/myorg/groups/{WORKSPACE_ID}/reports"
api_response = requests.get(reports_url, headers=headers)

if api_response.status_code != 200:
    print(f"Error fetching reports: {api_response.status_code}")
    print(api_response.text)
    exit()

reports_data = api_response.json()
print(f"\nFound {len(reports_data['value'])} reports in the workspace:")
for report in reports_data['value']:
    print(f"  - Report Name: {report['name']}, Report ID: {report['id']}")

# --- Step 3: Get Visualization Data by Running a DAX Query ---
# To get data, you need the Dataset ID. Let's assume you know it.
# You can get dataset IDs from the reports_data or another API call.
if reports_data['value']:
    # Let's pick the first report's dataset ID for this example
    DATASET_ID = reports_data['value'][0]['datasetId']
    print(f"\nQuerying dataset with ID: {DATASET_ID}")

    dax_query_url = f"https://api.powerbi.com/v1.0/myorg/datasets/{DATASET_ID}/executeQueries"

    # Define your DAX query
    # This example query gets the top 5 products by sales amount.
    # Replace 'Products'[Product Name] and 'Sales'[Sales Amount] with your actual table and column names.
    dax_query = {
    "queries": [
        {
            "query": "EVALUATE 'financials'"
        }
    ]
}
    query_response = requests.post(dax_query_url, headers=headers, data=json.dumps(dax_query))

    if query_response.status_code == 200:
        query_results = query_response.json()
        rows = query_results['results'][0]['tables'][0]['rows']
        
        # Convert the result to a Pandas DataFrame for easy analysis
        df = pd.DataFrame(rows)
        print("\n📊 DAX Query Results:")
        print(df)
    else:
        print(f"Error running DAX query: {query_response.status_code}")
        print(query_response.text)