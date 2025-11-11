import asyncio
from msgraph import GraphServiceClient
from msgraph.generated.users.item.online_meetings.online_meetings_request_builder import OnlineMeetingsRequestBuilder
from kiota_abstractions.base_request_configuration import RequestConfiguration
from azure.identity import DeviceCodeCredential
from dotenv import load_dotenv
import os
import requests
from requests.auth import HTTPBasicAuth
import json
from datetime import date

def device_code_callback(user_code, verification_url, expires_on):
    """Callback function to display the device code information"""
    print(f"\nPlease visit {verification_url} and enter the code: {user_code}")
    print(f"This code will expire at {expires_on}\n")

async def main():
  load_dotenv()
  # setup graph_client
  scopes = ["https://graph.microsoft.com/OnlineMeetings.Read"]
  tenant_id = 'common'
  # tenant_id = 'consumers'
  client_id = f'{os.getenv("AZURE_CLIENT_ID")}'
  
  if not client_id or client_id == 'None':
    raise ValueError("AZURE_CLIENT_ID environment variable is not set")
  
  # Create credential with explicit timeout and callback
  # timeout is in seconds (default is 900 seconds = 15 minutes)
  # Note: If you're experiencing expired code errors, try clearing the token cache
  # by deleting ~/.azure/msal_token_cache.json
  credential = DeviceCodeCredential(
      tenant_id=tenant_id, 
      client_id=client_id,
      prompt_callback=device_code_callback,
      timeout=900  # 15 minutes
  )
  graph_client = GraphServiceClient(credential, scopes)

  try:
    meeting_link = os.getenv("MEETING_LINK")
    query_params = OnlineMeetingsRequestBuilder.OnlineMeetingsRequestBuilderGetQueryParameters(
        filter=f"joinWebUrl eq '{meeting_link}'"
    )  
    req_config = RequestConfiguration(query_parameters=query_params)
    meetingInfo = await graph_client.me.online_meetings.get(request_configuration = req_config)
    # print(meetingInfo.value[0].id)
  except Exception as e:
    print(f"Error occurred: {e}")
    print("\nTroubleshooting tips:")
    print("1. Clear cached credentials: Delete ~/.azure/msal_token_cache.json")
    print("2. Verify your AZURE_CLIENT_ID is correct in your .env file")
    print("3. Check that your app registration has the correct redirect URIs configured")
    print("4. Ensure your account has the necessary permissions")
    raise

  # Confluence logic for creating a new page
  confluence_base_url = os.getenv("CONFLUENCE_BASE_URL")
  confluence_email = os.getenv("CONFLUENCE_EMAIL")
  confluence_api_key = os.getenv("CONFLUENCE_API_KEY")
  confluence_space_key = os.getenv("CONFLUENCE_SPACE_KEY") 
  meeting_notes_folder_id = os.getenv("MEETING_NOTES_FOLDER_ID")
  
  if not all([confluence_base_url, confluence_email, confluence_api_key, confluence_space_key]):
    raise ValueError("Missing required Confluence environment variables")
  
  auth = HTTPBasicAuth(confluence_email, confluence_api_key)
  headers = {
      "Content-Type": "application/json",
      "Accept": "application/json"
  }
  
  create_page_url = f"{confluence_base_url}/wiki/rest/api/content"
  payload = json.dumps({
    "type": "page",
    "title": f"{date.today().strftime('%Y-%m-%d')} Meeting Notes",
    "space": {
      "key": confluence_space_key
    },
    "body": {
      "storage": {
        "representation": "storage",
        "value": "Hello, world!"
      }
    }
  })
  
  create_response = requests.request("POST", create_page_url, auth=auth, headers=headers, data=payload)
  create_response.raise_for_status()  # Raise an exception for bad status codes
  
  created_page = create_response.json()
  page_id = created_page.get("id")
  
  if not page_id:
    raise ValueError("Failed to get page ID from create response")
  
  print(f"Created page with ID: {page_id}")
  print(json.dumps(created_page, sort_keys=True, indent=4, separators=(",", ": ")))
  
  # Move the page to the "Meeting Notes" folder if folder ID is provided
  if meeting_notes_folder_id:
    move_url = f"{confluence_base_url}/wiki/rest/api/content/{page_id}/move/append/{meeting_notes_folder_id}"
    move_response = requests.request("PUT", move_url, auth=auth, headers=headers)
    move_response.raise_for_status()
    
    move_result = move_response.json()
    print(f"\nSuccessfully moved page to Meeting Notes folder")
    print(json.dumps(move_result, sort_keys=True, indent=4, separators=(",", ": ")))
  else:
    print("\nNote: MEETING_NOTES_FOLDER_ID not set. Page was created but not moved to a folder.")

if __name__ == "__main__":
  asyncio.run(main())