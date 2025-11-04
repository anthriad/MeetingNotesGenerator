import asyncio
from msgraph import GraphServiceClient
from msgraph.generated.users.item.online_meetings.online_meetings_request_builder import OnlineMeetingsRequestBuilder
from kiota_abstractions.base_request_configuration import RequestConfiguration
from azure.identity import DeviceCodeCredential
from dotenv import load_dotenv
import os

async def main():
  load_dotenv()
  # setup graph_client
  scopes = ["https://graph.microsoft.com/OnlineMeetings.Read"]
  # tenant_id = 'common'
  tenant_id = 'consumers'
  client_id = f'{os.getenv("AZURE_CLIENT_ID")}'
  credential = DeviceCodeCredential(tenant_id=tenant_id, client_id=client_id)
  graph_client = GraphServiceClient(credential, scopes)

  meeting_link = os.getenv("MEETING_LINK")
  query_params = OnlineMeetingsRequestBuilder.OnlineMeetingsRequestBuilderGetQueryParameters(
      filter=f"joinWebUrl eq '{meeting_link}'"
  )  
  req_config = RequestConfiguration(query_parameters=query_params)
  meetingInfo = await graph_client.me.online_meetings.get(request_configuration = req_config)
  # print(meetingInfo.value[0].id)

if __name__ == "__main__":
  asyncio.run(main())