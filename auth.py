from azure.identity import DeviceCodeCredential

# Microsoft's well-known public client ID - no app registration needed
PUBLIC_CLIENT_ID = "14d82eec-204b-4c2f-b7e8-296a70dab67e"

SCOPES = [
    "https://graph.microsoft.com/Sites.Read.All",
    "https://graph.microsoft.com/Files.Read.All",
]


def get_credential(tenant_id: str) -> DeviceCodeCredential:
    """
    Returns a DeviceCodeCredential.
    On first use, prints a URL + code for the user to authenticate via browser.
    Token is cached automatically after first login.
    """
    return DeviceCodeCredential(
        tenant_id=tenant_id,
        client_id=PUBLIC_CLIENT_ID,
    )
