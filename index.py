import asyncio
import os
import mcp.server.stdio
from mcp.server import Server
from mcp.types import Tool, TextContent
import json

from auth import get_credential
from sharepoint import get_graph_client, list_sites, list_drives, list_files, search_files

TENANT_ID = os.environ.get("TENANT_ID", "")

server = Server("sharepoint-mcp")
credential = get_credential(TENANT_ID)
graph_client = get_graph_client(credential)


@server.list_tools()
async def handle_list_tools() -> list[Tool]:
    return [
        Tool(
            name="list_sharepoint_sites",
            description="List all SharePoint sites accessible to you",
            inputSchema={"type": "object", "properties": {}},
        ),
        Tool(
            name="list_drives",
            description="List document libraries in a SharePoint site",
            inputSchema={
                "type": "object",
                "required": ["site_id"],
                "properties": {
                    "site_id": {"type": "string", "description": "SharePoint site ID"},
                },
            },
        ),
        Tool(
            name="list_files",
            description="List files in a SharePoint document library",
            inputSchema={
                "type": "object",
                "required": ["site_id", "drive_id"],
                "properties": {
                    "site_id": {"type": "string", "description": "SharePoint site ID"},
                    "drive_id": {"type": "string", "description": "Drive/library ID"},
                    "folder_path": {"type": "string", "description": "Folder path (default: root)"},
                },
            },
        ),
        Tool(
            name="search_sharepoint",
            description="Search for files and content across SharePoint",
            inputSchema={
                "type": "object",
                "required": ["query"],
                "properties": {
                    "query": {"type": "string", "description": "Search query"},
                },
            },
        ),
    ]


@server.call_tool()
async def handle_call_tool(name: str, arguments: dict):
    try:
        if name == "list_sharepoint_sites":
            result = await list_sites(graph_client)

        elif name == "list_drives":
            result = await list_drives(graph_client, arguments["site_id"])

        elif name == "list_files":
            result = await list_files(
                graph_client,
                arguments["site_id"],
                arguments["drive_id"],
                arguments.get("folder_path", "root"),
            )

        elif name == "search_sharepoint":
            result = await search_files(graph_client, arguments["query"])

        else:
            result = {"error": f"Unknown tool: {name}"}

        return [TextContent(type="text", text=json.dumps(result, indent=2))]

    except Exception as e:
        return [TextContent(type="text", text=f"Error: {str(e)}")]


async def main():
    async with mcp.server.stdio.stdio_server() as (read_stream, write_stream):
        await server.run(read_stream, write_stream, server.create_initialization_options())


if __name__ == "__main__":
    asyncio.run(main())
