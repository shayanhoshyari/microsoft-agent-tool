"""Low-level Microsoft Graph API client with auth and retry."""

import random
import time

import requests

from microsoft_tool.auth import get_token

_BASE_V1 = "https://graph.microsoft.com/v1.0"
_BASE_BETA = "https://graph.microsoft.com/beta"
_RETRYABLE_STATUS = (429, 503, 504)


# ── Public API ────────────────────────────────────────────────────────────


def graph_get(path: str, *, beta: bool = False, params: dict | None = None) -> requests.Response:
    """GET request to Graph API."""
    return _request("GET", path, beta=beta, params=params)


def graph_post(path: str, *, beta: bool = False, json: dict | None = None) -> requests.Response:
    """POST request to Graph API."""
    return _request("POST", path, beta=beta, json=json)


def graph_patch(path: str, *, beta: bool = False, json: dict | None = None) -> requests.Response:
    """PATCH request to Graph API."""
    return _request("PATCH", path, beta=beta, json=json)


def graph_delete(path: str, *, beta: bool = False) -> requests.Response:
    """DELETE request to Graph API."""
    return _request("DELETE", path, beta=beta)


def graph_put_binary(path: str, data: bytes, content_type: str = "application/octet-stream") -> requests.Response:
    """PUT binary data to Graph API (for file uploads)."""
    token = get_token()
    base = _BASE_V1
    url = f"{base}{path}" if path.startswith("/") else path
    return _request_with_retry(
        "PUT",
        url,
        headers={"Authorization": f"Bearer {token}", "Content-Type": content_type},
        data=data,
    )


# ── Private ───────────────────────────────────────────────────────────────


def _request(
    method: str,
    path: str,
    *,
    beta: bool = False,
    params: dict | None = None,
    json: dict | None = None,
) -> requests.Response:
    token = get_token()
    base = _BASE_BETA if beta else _BASE_V1
    url = f"{base}{path}" if path.startswith("/") else path
    return _request_with_retry(
        method,
        url,
        headers={"Authorization": f"Bearer {token}", "Content-Type": "application/json"},
        params=params,
        json=json,
    )


def _request_with_retry(
    method: str,
    url: str,
    *,
    headers: dict | None = None,
    params: dict | None = None,
    json: dict | None = None,
    data: bytes | None = None,
    max_attempts: int = 3,
) -> requests.Response:
    last_response = None
    for attempt in range(max_attempts):
        try:
            r = requests.request(
                method,
                url,
                headers=headers,
                params=params,
                json=json,
                data=data,
                timeout=60,
            )
            if r.status_code not in _RETRYABLE_STATUS:
                return r
            last_response = r
        except requests.exceptions.RequestException:
            if attempt == max_attempts - 1:
                raise
        delay = (2**attempt) + random.random()
        time.sleep(delay)
    assert last_response is not None
    return last_response
