"""Utility functions for URL parsing and common operations."""

import base64
import re
import urllib.parse


def is_url(value: str) -> bool:
    """Return True if value is an http(s) URL."""
    return value.strip().lower().startswith(("http://", "https://"))


def encode_sharing_url(url: str) -> str:
    """Encode a SharePoint/OneDrive URL as a Graph shares ID (``u!`` + unpadded base64url)."""
    encoded = base64.urlsafe_b64encode(url.strip().encode()).decode().rstrip("=")
    return f"u!{encoded}"


def parse_sharepoint_url(url: str) -> dict:
    """Parse a SharePoint/OneDrive sharing URL into site_url and file_path.

    Handles URLs like:
    - https://contoso.sharepoint.com/:x:/r/sites/Team/Shared%20Documents/path/file.xlsx?d=w...
    - https://contoso-my.sharepoint.com/personal/user_contoso_com/_layouts/15/stream.aspx?id=%2F...%2Ffile.mp4
    - https://contoso.sharepoint.com/sites/SiteName/Shared Documents/file.txt

    Returns:
        {"site_url": "...", "file_path": "...", "file_name": "..."}
    """
    parsed = urllib.parse.urlparse(url)
    path = urllib.parse.unquote(parsed.path)

    path = re.sub(r"^/:[a-z]:/[a-z]/", "/", path)

    if "_layouts/15/stream.aspx" in path:
        params = urllib.parse.parse_qs(parsed.query)
        if "id" in params:
            path = urllib.parse.unquote(params["id"][0])

    host = f"{parsed.scheme}://{parsed.netloc}"

    site_match = re.match(r"(/(?:sites|personal)/[^/]+)", path)
    if site_match:
        site_path = site_match.group(1)
        site_url = f"{host}{site_path}"
        file_path = path[len(site_path) :]
    else:
        site_url = host
        file_path = path

    file_path = file_path.rstrip("/")
    file_name = file_path.rsplit("/", 1)[-1] if "/" in file_path else file_path

    return {
        "site_url": site_url,
        "file_path": file_path,
        "file_name": file_name,
    }


def parse_recap_url(url: str) -> dict:
    """Parse a Teams meetingrecap URL into its constituent parameters.

    Input: https://teams.microsoft.com/l/meetingrecap?driveId=...&masterICalUid=...&...
    Returns: dict of decoded query parameters (single-value).
    """
    parsed = urllib.parse.urlparse(url)
    params = urllib.parse.parse_qs(parsed.query)
    return {k: urllib.parse.unquote(v[0]) for k, v in params.items()}


def truncate_content(content: str, max_chars: int = 500_000) -> str:
    """Truncate content if it exceeds max size, with a note."""
    if len(content) <= max_chars:
        return content
    return content[:max_chars] + f"\n\n[Content truncated — showing first {max_chars:,} of {len(content):,} characters]"
