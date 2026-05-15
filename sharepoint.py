from msgraph import GraphServiceClient
from azure.identity import DeviceCodeCredential


def get_graph_client(credential: DeviceCodeCredential) -> GraphServiceClient:
    return GraphServiceClient(credential)


async def list_sites(client: GraphServiceClient) -> list[dict]:
    """List all SharePoint sites accessible to the user."""
    result = await client.sites.get()
    sites = []
    if result and result.value:
        for site in result.value:
            sites.append({
                "id": site.id,
                "name": site.display_name,
                "url": site.web_url,
            })
    return sites


async def list_drives(client: GraphServiceClient, site_id: str) -> list[dict]:
    """List document libraries (drives) in a SharePoint site."""
    result = await client.sites.by_site_id(site_id).drives.get()
    drives = []
    if result and result.value:
        for drive in result.value:
            drives.append({
                "id": drive.id,
                "name": drive.name,
                "url": drive.web_url,
            })
    return drives


async def list_files(client: GraphServiceClient, site_id: str, drive_id: str, folder_path: str = "root") -> list[dict]:
    """List files in a SharePoint document library folder."""
    if folder_path == "root":
        result = await client.sites.by_site_id(site_id).drives.by_drive_id(drive_id).root.children.get()
    else:
        result = await client.sites.by_site_id(site_id).drives.by_drive_id(drive_id).root.item_with_path(folder_path).children.get()

    files = []
    if result and result.value:
        for item in result.value:
            files.append({
                "id": item.id,
                "name": item.name,
                "size": item.size,
                "url": item.web_url,
                "is_folder": item.folder is not None,
                "last_modified": str(item.last_modified_date_time) if item.last_modified_date_time else None,
            })
    return files


async def search_files(client: GraphServiceClient, query: str) -> list[dict]:
    """Search for files across SharePoint."""
    from msgraph.generated.search.query.query_post_request_body import QueryPostRequestBody
    from msgraph.generated.models.search_request import SearchRequest
    from msgraph.generated.models.entity_type import EntityType

    request_body = QueryPostRequestBody(
        requests=[
            SearchRequest(
                entity_types=[EntityType.DriveItem],
                query={"query_string": {"query": query}},
                size=25,
            )
        ]
    )

    result = await client.search.query.post(request_body)
    files = []
    if result and result.value:
        for response in result.value:
            if response.hits_containers:
                for container in response.hits_containers:
                    if container.hits:
                        for hit in container.hits:
                            resource = hit.resource
                            files.append({
                                "id": resource.id if hasattr(resource, "id") else None,
                                "name": resource.name if hasattr(resource, "name") else None,
                                "url": resource.web_url if hasattr(resource, "web_url") else None,
                                "summary": hit.summary,
                            })
    return files
