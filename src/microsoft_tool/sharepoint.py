"""SharePoint/OneDrive operations via Microsoft Graph API."""

import functools
import os
import tempfile
import urllib.parse

import requests

from microsoft_tool.graph import graph_get, graph_post, graph_put_binary
from microsoft_tool.utils import encode_sharing_url, is_url

_MAX_FILE_SIZE = 250 * 1024 * 1024  # 250 MB (Graph simple upload limit)


# ── Public API ────────────────────────────────────────────────────────────


def resolve_drive_id(site_url: str | None = None) -> str:
    """Get the default drive ID for a site URL, or the user's own OneDrive when site_url is empty."""
    if not site_url:
        return _my_drive_id()
    site_id = _resolve_site_id(site_url)
    r = graph_get(f"/sites/{site_id}/drive")
    r.raise_for_status()
    drive_id = r.json().get("id")
    if not drive_id:
        raise RuntimeError(f"Could not get drive ID for {site_url}")
    return drive_id


def search_files(query: str, site_url: str | None = None) -> list[dict]:
    """Search files by name or content. Tenant-wide by default."""
    kql = query
    if site_url:
        kql = f"{query} path:{site_url}"

    r = graph_post(
        "/search/query",
        json={
            "requests": [
                {
                    "entityTypes": ["driveItem"],
                    "query": {"queryString": kql},
                    "from": 0,
                    "size": 20,
                }
            ]
        },
    )
    r.raise_for_status()
    containers = r.json().get("value", [{}])[0].get("hitsContainers", [{}])
    hits = containers[0].get("hits", []) if containers else []
    return [_hit_to_file_result(h) for h in hits]


def list_files(
    path: str | None = None,
    site_url: str | None = None,
) -> list[dict]:
    """List files in a SharePoint/OneDrive folder. `path` may be a folder URL or sharing link."""
    if path and is_url(path):
        r = graph_get(f"/shares/{encode_sharing_url(path)}/driveItem/children?$orderby=lastModifiedDateTime desc")
        r.raise_for_status()
        return [_item_to_file_result(f) for f in r.json().get("value", [])]

    drive_id = resolve_drive_id(site_url)
    if path:
        r = graph_get(f"/drives/{drive_id}/root:/{path.strip('/')}:/children?$orderby=lastModifiedDateTime desc")
    else:
        r = graph_get(f"/drives/{drive_id}/root/children?$orderby=lastModifiedDateTime desc")
    r.raise_for_status()
    return [_item_to_file_result(f) for f in r.json().get("value", [])]


def download_file(path: str, site_url: str | None = None) -> str:
    """Download a file to a local temp path. Binary-safe. `path` may be a file URL or sharing link."""
    if is_url(path):
        r = graph_get(f"/shares/{encode_sharing_url(path)}/driveItem")
    else:
        drive_id = resolve_drive_id(site_url)
        r = graph_get(f"/drives/{drive_id}/root:/{path.strip('/')}")
    r.raise_for_status()
    item = r.json()
    if "folder" in item:
        raise RuntimeError(f"{item.get('name', path)} is a folder; use list-files to browse it.")

    file_size = item.get("size", 0)
    if file_size > _MAX_FILE_SIZE:
        raise RuntimeError(
            f"File is {file_size / 1024 / 1024:.0f} MB, exceeds 250 MB limit. Please download manually via browser."
        )

    download_url = item.get("@microsoft.graph.downloadUrl")
    if not download_url:
        raise RuntimeError(f"No download URL for {path}")

    r2 = requests.get(download_url, timeout=120)
    r2.raise_for_status()

    filename = item.get("name") or path.rsplit("/", 1)[-1]
    suffix = "." + filename.rsplit(".", 1)[-1] if "." in filename else ""
    tmp = tempfile.NamedTemporaryFile(delete=False, suffix=suffix, prefix="m365_")
    tmp.write(r2.content)
    tmp.close()
    return tmp.name


def upload_file(path: str, local_path: str, site_url: str | None = None) -> dict:
    """Upload a local file to SharePoint/OneDrive. Binary-safe."""
    drive_id = resolve_drive_id(site_url)
    file_size = os.path.getsize(local_path)
    if file_size > _MAX_FILE_SIZE:
        raise RuntimeError(
            f"File is {file_size / 1024 / 1024:.0f} MB, exceeds 250 MB limit. Please upload manually via browser."
        )

    with open(local_path, "rb") as f:
        data = f.read()
    clean_path = path.strip("/")
    r = graph_put_binary(f"/drives/{drive_id}/root:/{clean_path}:/content", data)
    r.raise_for_status()
    result = r.json()
    return {
        "status": "uploaded",
        "name": result.get("name", clean_path.rsplit("/", 1)[-1]),
        "path": result.get("webUrl", path),
        "size": len(data),
    }


def tenant_search(query: str, size: int = 10) -> list[dict]:
    """Tenant-wide search via Microsoft Search API. Returns raw hit resources with driveId/itemId."""
    r = graph_post(
        "/search/query",
        json={
            "requests": [
                {
                    "entityTypes": ["driveItem"],
                    "query": {"queryString": query},
                    "from": 0,
                    "size": size,
                }
            ]
        },
    )
    r.raise_for_status()
    containers = r.json().get("value", [{}])[0].get("hitsContainers", [{}])
    hits = containers[0].get("hits", []) if containers else []
    return [h.get("resource", {}) for h in hits]


def list_shared_files(shared_by: str | None = None) -> list[dict]:
    """List files shared with the current user, optionally filtered by sharer."""
    r = graph_get("/me/drive/sharedWithMe")
    r.raise_for_status()
    items = r.json().get("value", [])

    if shared_by:
        needle = shared_by.lower()
        items = [i for i in items if _shared_by_matches(i, needle)]

    return [
        {
            "name": i.get("name", ""),
            "path": i.get("webUrl", i.get("remoteItem", {}).get("webUrl", "")),
            "size": str(i.get("size", i.get("remoteItem", {}).get("size", ""))),
            "modified": i.get("lastModifiedDateTime", i.get("remoteItem", {}).get("lastModifiedDateTime", "")),
            "shared_by": (
                i.get("remoteItem", {}).get("shared", {}).get("sharedBy", {}).get("user", {}).get("displayName", "")
            ),
        }
        for i in items
    ]


# ── Private ───────────────────────────────────────────────────────────────


@functools.cache
def _my_drive_id() -> str:
    """The signed-in user's OneDrive drive ID, fetched once per server process."""
    r = graph_get("/me/drive")
    r.raise_for_status()
    drive_id = r.json().get("id")
    if not drive_id:
        raise RuntimeError("Could not get the ID of your OneDrive")
    return drive_id


def _resolve_site_id(site_url: str) -> str:
    """Resolve a SharePoint site URL to a Graph site ID."""
    parsed = urllib.parse.urlparse(site_url)
    hostname = parsed.netloc
    site_path = parsed.path.rstrip("/")
    r = graph_get(f"/sites/{hostname}:{site_path}")
    r.raise_for_status()
    site_id = r.json().get("id")
    if not site_id:
        raise RuntimeError(f"Could not resolve site ID for {site_url}")
    return site_id


def _shared_by_matches(item: dict, needle: str) -> bool:
    user = item.get("remoteItem", {}).get("shared", {}).get("sharedBy", {}).get("user", {})
    name = str(user.get("displayName", "")).lower()
    email = str(user.get("email", "")).lower()
    return needle in name or needle in email


def _item_to_file_result(item: dict) -> dict:
    return {
        "name": item.get("name", ""),
        "path": item.get("webUrl", ""),
        "size": str(item.get("size", "")),
        "modified": item.get("lastModifiedDateTime", ""),
    }


def _hit_to_file_result(hit: dict) -> dict:
    """Convert a Microsoft Search hit to a normalized file result."""
    res = hit.get("resource", {})
    name = res.get("name", "")
    return {
        "title": name,
        "path": res.get("webUrl", ""),
        "extension": name.rsplit(".", 1)[-1] if "." in name else "",
        "size": str(res.get("size", "")),
        "site_url": res.get("parentReference", {}).get("siteId", ""),
    }
