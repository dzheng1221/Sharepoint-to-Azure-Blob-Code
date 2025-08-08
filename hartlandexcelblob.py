import os
import requests
from dotenv import load_dotenv
from azure.storage.blob import BlobServiceClient
from msal import PublicClientApplication

# Load environment variables
load_dotenv()
AZURE_CONNECTION_STRING = os.getenv("AZURE_CONNECTION_STRING")
AZURE_CONTAINER_NAME = os.getenv("AZURE_CONTAINER_NAME")
SITE_ID = os.getenv("SITE_ID")
DRIVE_ID = os.getenv("DRIVE_ID")
# ITEM_ID is no longer needed - we'll auto-discover all Excel files

# Step 1: Interactive authentication (no app registration needed)
# Using a well-known public client that supports the required scopes
CLIENT_ID = "14d82eec-204b-4c2f-b7e8-296a70dab67e"  # Microsoft Graph PowerShell
AUTHORITY = "https://login.microsoftonline.com/common"
SCOPES = [
    "https://graph.microsoft.com/Files.Read.All",
    "https://graph.microsoft.com/Sites.Read.All"
]

# Create MSAL public client
app = PublicClientApplication(
    client_id=CLIENT_ID,
    authority=AUTHORITY
)

print("Authenticating with your Microsoft account...")

# Try to get token silently first (if you've authenticated before)
accounts = app.get_accounts()
result = None

if accounts:
    print("Found existing account...")
    result = app.acquire_token_silent(SCOPES, account=accounts[0])

if not result:
    # Interactive authentication - opens browser
    print("Opening browser for authentication...")
    result = app.acquire_token_interactive(scopes=SCOPES)

if "access_token" not in result:
    raise Exception(f"Authentication failed: {result.get('error_description', 'Unknown error')}")

access_token = result["access_token"]
print("Authentication successful!")

headers = {
    "Authorization": f"Bearer {access_token}"
}

# Step 2: Auto-discover and upload all Excel files
print("Discovering Excel files in SharePoint...")

# List all files in the SharePoint drive
list_url = f"https://graph.microsoft.com/v1.0/sites/{SITE_ID}/drives/{DRIVE_ID}/root/children"
response = requests.get(list_url, headers=headers)

if response.status_code != 200:
    raise Exception(f"Failed to list SharePoint files: {response.status_code} - {response.text}")

files_data = response.json()

# Filter for Excel files
excel_files = []
for item in files_data.get('value', []):
    file_name = item.get('name', '')
    if file_name.endswith(('.xlsx', '.xls')):
        excel_files.append({
            'name': file_name,
            'id': item.get('id'),
            'size': item.get('size', 0),
            'modified': item.get('lastModifiedDateTime', 'Unknown')
        })

if not excel_files:
    print("No Excel files found in SharePoint drive")
    exit()

print(f"Found {len(excel_files)} Excel file(s):")
for i, file_info in enumerate(excel_files, 1):
    print(f"  {i}. {file_info['name']} ({file_info['size']:,} bytes)")

# Initialize Azure Blob Storage client
blob_service_client = BlobServiceClient.from_connection_string(AZURE_CONNECTION_STRING)

# Process each Excel file
successful_uploads = 0
failed_uploads = []

for i, file_info in enumerate(excel_files, 1):
    file_name = file_info['name']
    file_id = file_info['id']
    file_size = file_info['size']
    
    print(f"\nProcessing file {i}/{len(excel_files)}: {file_name}")
    
    try:
        # Download file content
        download_url = f"https://graph.microsoft.com/v1.0/sites/{SITE_ID}/drives/{DRIVE_ID}/items/{file_id}/content"
        download_response = requests.get(download_url, headers=headers)
        
        if download_response.status_code != 200:
            raise Exception(f"Failed to download: {download_response.status_code} - {download_response.text}")
        
        # Upload directly to Azure Blob Storage from memory
        print(f"Uploading '{file_name}' ({file_size:,} bytes) directly to blob storage...")
        blob_client = blob_service_client.get_blob_client(container=AZURE_CONTAINER_NAME, blob=file_name)
        blob_client.upload_blob(download_response.content, overwrite=True)
        print(f"Uploaded '{file_name}' directly to Azure Blob")
        
        successful_uploads += 1
        
    except Exception as e:
        print(f"Failed to process '{file_name}': {str(e)}")
        failed_uploads.append(file_name)

# Summary
print(f"\nSUMMARY:")
print(f"Successfully uploaded: {successful_uploads}/{len(excel_files)} files")
if failed_uploads:
    print(f"Failed uploads: {failed_uploads}")
print(f"Destination: Azure Blob container '{AZURE_CONTAINER_NAME}'")
print(f"No local files saved - all uploaded directly to cloud!")
