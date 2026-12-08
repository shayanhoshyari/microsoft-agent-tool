"""OAuth token management for Microsoft Graph API, using the Entra ID app set by `microsoft-tool configure`."""

import base64
import hashlib
import http.server
import json
import os
import secrets
import threading
import time
import urllib.parse
import webbrowser
from pathlib import Path

import psutil
import requests

REDIRECT_URI = "http://localhost:8400/callback"
REDIRECT_PORT = 8400

SCOPES = [
    "User.Read",
    "Files.ReadWrite.All",
    "Sites.ReadWrite.All",
    "OnlineMeetings.Read",
    "OnlineMeetingTranscript.Read.All",
    "Mail.ReadWrite",
    "Calendars.ReadWrite",
]

_LOGIN_URL = "https://login.microsoftonline.com"
_AUTH_HINT = "microsoft-tool auth"
_CONFIGURE_HINT = "microsoft-tool configure --client-id <app-id> --tenant-id <tenant-id>"

_token_lock = threading.Lock()


class AuthError(Exception):
    """Raised when authentication is needed.

    message: user-facing instructions, printed as-is.
    """


# ── Public API ────────────────────────────────────────────────────────────


def config_dir() -> Path:
    """$MICROSOFT_TOOL_STATE_DIR, else $XDG_STATE_HOME/microsoft-tool (default ~/.local/state/microsoft-tool)."""
    override = os.environ.get("MICROSOFT_TOOL_STATE_DIR")
    if override:
        return Path(override).expanduser()
    state_home = os.environ.get("XDG_STATE_HOME")
    return (Path(state_home) if state_home else Path.home() / ".local" / "state") / "microsoft-tool"


def configure(client_id: str, tenant_id: str) -> Path:
    """Save the Entra ID app (client) ID and tenant ID. Switching app or tenant drops the old tokens."""
    client_id, tenant_id = client_id.strip(), tenant_id.strip()
    for label, value in (("client ID", client_id), ("tenant ID", tenant_id)):
        if not value or any(c.isspace() or c == "/" for c in value):
            raise ValueError(f"Invalid {label}: {value!r}")
    new = {"client_id": client_id, "tenant_id": tenant_id}
    path = config_dir() / "config.json"
    if _read_json(path) != new:
        (config_dir() / "state.json").unlink(missing_ok=True)
    _write_private_json(path, new)
    return path


def get_token() -> str:
    """Get a valid access token: the cached one, else a silently refreshed one.

    Raises AuthError naming `microsoft-tool auth` when neither works; no sign-in is started here.
    """
    with _token_lock:
        _app()
        state = _load_state()

        access_token = state.get("access_token")
        expires_at = state.get("expires_at", 0)

        if access_token and time.time() < expires_at - 60:
            return access_token

        refresh_error = ""
        refresh_token = state.get("refresh_token")
        if refresh_token:
            try:
                new_state = _refresh_tokens(refresh_token)
                _save_state(new_state)
                return new_state["access_token"]
            except Exception as exc:
                refresh_error = str(exc)

        reason = f"Silent token refresh failed: {refresh_error}\n\n" if refresh_error else ""
        raise AuthError(f"{reason}Not signed in to Microsoft 365. Sign in in a terminal:\n  {_AUTH_HINT}")


def authenticate_interactive() -> dict:
    """Run the full interactive OAuth flow (opens browser, blocks). Returns token state dict.

    Used by `microsoft-tool auth`.
    """
    verifier, challenge = _make_pkce()
    state_param = secrets.token_urlsafe(16)
    auth_url = _build_auth_url(challenge, state_param)

    server, code_holder, error_holder = _create_callback_server(state_param)
    print("Opening browser for Microsoft 365 authentication...")
    print(f"If the browser doesn't open, visit:\n{auth_url}\n")
    print(
        "If the browser shows 'connection refused' after signing in (remote or SSH session), copy the full\n"
        'URL from its address bar and run on this machine: curl "<paste the full URL here>"\n'
    )
    webbrowser.open(auth_url)

    try:
        server.handle_request()
    finally:
        server.server_close()

    if error_holder:
        raise AuthError(f"OAuth error: {error_holder[0]}")
    if not code_holder:
        raise AuthError("No authorization code received (timeout). Try again.")

    code = code_holder[0]
    print("Got authorization code, exchanging for tokens...")

    token_state = _exchange_code(code, verifier)
    _save_state(token_state)
    return token_state


# ── Private ───────────────────────────────────────────────────────────────


def _make_pkce() -> tuple[str, str]:
    verifier = secrets.token_urlsafe(32)
    digest = hashlib.sha256(verifier.encode()).digest()
    challenge = base64.urlsafe_b64encode(digest).rstrip(b"=").decode()
    return verifier, challenge


def _app() -> dict[str, str]:
    """Return the configured {client_id, tenant_id}, or raise AuthError naming the configure command."""
    config = _read_json(config_dir() / "config.json")
    if not config.get("client_id") or not config.get("tenant_id"):
        raise AuthError(
            "Microsoft Tool is not configured with an Entra ID app. Run in a terminal:\n"
            f"  {_CONFIGURE_HINT}\n"
            "See INSTALL.md for registering the app."
        )
    return config


def _endpoint(name: str) -> str:
    return f"{_LOGIN_URL}/{_app()['tenant_id']}/oauth2/v2.0/{name}"


def _build_auth_url(challenge: str, state: str) -> str:
    return f"{_endpoint('authorize')}?" + urllib.parse.urlencode(
        {
            "client_id": _app()["client_id"],
            "response_type": "code",
            "redirect_uri": REDIRECT_URI,
            "scope": " ".join(SCOPES) + " offline_access",
            "state": state,
            "code_challenge": challenge,
            "code_challenge_method": "S256",
        }
    )


def _make_callback_handler(
    expected_state: str, code_holder: list[str], error_holder: list[str]
) -> type[http.server.BaseHTTPRequestHandler]:
    class Handler(http.server.BaseHTTPRequestHandler):
        def do_GET(self) -> None:
            qs = urllib.parse.parse_qs(urllib.parse.urlparse(self.path).query)
            if "error" in qs:
                error_holder.append(f"{qs['error'][0]}: {qs.get('error_description', [''])[0]}")
                self.send_response(400)
                self.end_headers()
                self.wfile.write(b"Authentication failed. Check the terminal for details.")
                return
            returned_state = qs.get("state", [""])[0]
            if returned_state != expected_state:
                self.send_response(400)
                self.end_headers()
                self.wfile.write(b"State mismatch. Try again.")
                return
            code_holder.append(qs["code"][0])
            self.send_response(200)
            self.end_headers()
            self.wfile.write(b"Authentication complete. You can close this tab and return to the terminal.")

        def log_message(self, format: str, *args: object) -> None:  # noqa: ANN401, ARG002
            pass

    return Handler


def _create_callback_server(expected_state: str) -> tuple[http.server.HTTPServer, list[str], list[str]]:
    code_holder: list[str] = []
    error_holder: list[str] = []
    handler_cls = _make_callback_handler(expected_state, code_holder, error_holder)

    try:
        server = http.server.HTTPServer(("127.0.0.1", REDIRECT_PORT), handler_cls)
    except OSError:
        owner = _get_port_owner(REDIRECT_PORT)
        raise AuthError(f"Port {REDIRECT_PORT} is already in use by {owner}. Free the port and try again.")

    server.timeout = 120
    return server, code_holder, error_holder


def _get_port_owner(port: int) -> str:
    try:
        for conn in psutil.net_connections(kind="inet"):
            if conn.laddr.port == port and conn.status == psutil.CONN_LISTEN:
                if conn.pid:
                    try:
                        return f"{psutil.Process(conn.pid).name()} (PID {conn.pid})"
                    except (psutil.NoSuchProcess, psutil.AccessDenied):
                        return f"PID {conn.pid}"
    except psutil.AccessDenied:
        pass
    return "another process"


def _exchange_code(code: str, verifier: str) -> dict:
    r = requests.post(
        _endpoint("token"),
        data={
            "client_id": _app()["client_id"],
            "grant_type": "authorization_code",
            "code": code,
            "redirect_uri": REDIRECT_URI,
            "code_verifier": verifier,
        },
        timeout=30,
    )
    r.raise_for_status()
    body = r.json()
    if "error" in body:
        raise AuthError(f"Token exchange failed: {body.get('error_description', body['error'])}")
    return _parse_token_response(body)


def _refresh_tokens(refresh_token: str) -> dict:
    r = requests.post(
        _endpoint("token"),
        data={
            "client_id": _app()["client_id"],
            "grant_type": "refresh_token",
            "refresh_token": refresh_token,
            "scope": " ".join(SCOPES) + " offline_access",
        },
        timeout=30,
    )
    try:
        body = r.json()
    except ValueError:
        body = {}
    if "error" in body:
        raise AuthError(f"{body['error']}: {body.get('error_description', '')}".rstrip(": "))
    r.raise_for_status()
    return _parse_token_response(body)


def _parse_token_response(body: dict) -> dict:
    return {
        "access_token": body["access_token"],
        "refresh_token": body.get("refresh_token", ""),
        "expires_at": time.time() + body.get("expires_in", 3600),
    }


def _load_state() -> dict:
    return _read_json(config_dir() / "state.json")


def _save_state(data: dict) -> None:
    _write_private_json(config_dir() / "state.json", data)


def _read_json(path: Path) -> dict:
    try:
        value = json.loads(path.read_text())
    except FileNotFoundError:
        return {}
    return value if isinstance(value, dict) else {}


def _write_private_json(path: Path, data: dict) -> None:
    """Write JSON readable only by the user, atomically (temp file + rename)."""
    path.parent.mkdir(parents=True, exist_ok=True)
    os.chmod(path.parent, 0o700)
    tmp = path.with_suffix(".tmp")
    tmp.write_text(json.dumps(data, indent=2) + "\n")
    os.chmod(tmp, 0o600)
    tmp.replace(path)
