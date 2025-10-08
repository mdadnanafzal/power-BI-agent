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

# --- Step 2: Get Metadata (List of Reports) ---
reports_url = f"https://api.powerbi.com/v1.0/myorg/groups/{WORKSPACE_ID}/reports"
api_response = requests.get(reports_url, headers=headers)

if api_response.status_code != 200:
    print(f"Error fetching reports: {api_response.status_code}")
    print(api_response.text)
    exit()

reports_data = api_response.json()
print(f"\nFound {len(reports_data['value'])} reports in the workspace.")

# --- Step 3: Get Pages and Visuals for Each Report ---
# This is the new section to get pages and visuals
print("\n🔍 Retrieving Pages and Visuals for each report...")

for report in reports_data['value']:
    report_id = report['id']
    report_name = report['name']
    print(f"\n--------------------------------------------------")
    print(f"📊 REPORT: {report_name} (ID: {report_id})")
    print(f"--------------------------------------------------")
    
    # Get Pages in the report
    pages_url = f"https://api.powerbi.com/v1.0/myorg/groups/{WORKSPACE_ID}/reports/{report_id}/pages"
    pages_response = requests.get(pages_url, headers=headers)
    
    if pages_response.status_code == 200:
        pages_data = pages_response.json()['value']
        
        for page in pages_data:
            page_name = page['name']
            page_display_name = page['displayName']
            print(f"  📄 Page: {page_display_name} (Name: {page_name})")
            
            # Get Visuals on the page
            visuals_url = f"https://api.powerbi.com/v1.0/myorg/groups/{WORKSPACE_ID}/reports/{report_id}/pages/{page_name}/visuals"
            visuals_response = requests.get(visuals_url, headers=headers)
            
            if visuals_response.status_code == 200:
                visuals_data = visuals_response.json()['value']
                if not visuals_data:
                    print("    - No visuals found on this page.")
                for visual in visuals_data:
                    visual_title = visual.get('title', 'N/A') # Use .get() for safety
                    visual_type = visual.get('type', 'N/A')
                    print(f"    🖼️ Visual Title: '{visual_title}', Type: '{visual_type}'")
            else:
                print(f"    - Error fetching visuals for page '{page_display_name}': {visuals_response.status_code}")
                print(f"      {visuals_response.text}")

    else:
        print(f"  - Error fetching pages for report '{report_name}': {pages_response.status_code}")
        print(f"    {pages_response.text}")


# --- Step 4: (Optional) Get Visualization Data by Running a DAX Query ---
print("\n--------------------------------------------------")
print("Executing example DAX query on the first report's dataset...")
if reports_data['value']:
    # Let's pick the first report's dataset ID for this example
    DATASET_ID = reports_data['value'][0]['datasetId']
    print(f"\nQuerying dataset with ID: {DATASET_ID}")

    dax_query_url = f"https://api.powerbi.com/v1.0/myorg/datasets/{DATASET_ID}/executeQueries"

    # Define your DAX query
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
        print("\n📊 DAX Query Results (from 'financials' table):")
        print(df.head()) # Print first 5 rows to keep it concise
    else:
        print(f"Error running DAX query: {query_response.status_code}")
        print(query_response.text)