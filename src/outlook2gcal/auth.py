"""Microsoft sign-in: cached token first, browser only when needed."""

import time
import webbrowser
from collections.abc import Callable
from http.server import BaseHTTPRequestHandler, HTTPServer
from urllib.parse import parse_qsl, urlparse

import msal
import requests

from .config import MicrosoftConfig, config_dir, read_private, write_private

# MSAL adds the OpenID scopes (openid, profile, offline_access) by itself.
SCOPES = ["https://graph.microsoft.com/Calendars.Read"]
REDIRECT_PORT = 5050
REDIRECT_PATH = "/auth/callback"
REDIRECT_URI = f"http://localhost:{REDIRECT_PORT}{REDIRECT_PATH}"
SIGN_IN_TIMEOUT = 300


class AuthError(Exception):
    """Sign-in failed."""


class SignInRequired(AuthError):
    """No usable cached token, and the browser was not allowed."""


def get_token(
    config: MicrosoftConfig,
    *,
    allow_browser: bool = True,
    app_factory: Callable = msal.ConfidentialClientApplication,
    receive: Callable[[str], dict] | None = None,
) -> str:
    """Return a Graph access token."""
    cache_path = config_dir() / "ms_token_cache.json"
    cache = msal.SerializableTokenCache()
    stored = read_private(cache_path)
    if stored:
        try:
            cache.deserialize(stored)
        except ValueError:
            cache = msal.SerializableTokenCache()  # damaged cache: sign in again

    try:
        try:
            app = app_factory(
                config.client_id,
                client_credential=config.client_secret,
                authority=f"https://login.microsoftonline.com/{config.tenant_id}",
                token_cache=cache,
            )
        except ValueError:
            # The original message contains the tenant ID.
            raise AuthError("Microsoft did not accept the tenant. Check MS_TENANT_ID") from None
        accounts = app.get_accounts()
        result = app.acquire_token_silent(SCOPES, account=accounts[0]) if accounts else None
        if not result or "access_token" not in result:
            if not allow_browser:
                raise SignInRequired("Sign-in needed. Run again without --no-browser.")
            result = _browser_sign_in(app, receive or receive_callback)
    except requests.RequestException:
        # The original message contains the tenant ID in the URL.
        raise AuthError("Could not reach the Microsoft sign-in service") from None
    finally:
        if cache.has_state_changed:
            write_private(cache_path, cache.serialize())
    return result["access_token"]


def _browser_sign_in(app, receive: Callable[[str], dict]) -> dict:
    # The flow carries the state, nonce and PKCE verifier that MSAL checks afterwards.
    flow = app.initiate_auth_code_flow(SCOPES, redirect_uri=REDIRECT_URI)
    if "auth_uri" not in flow:
        raise AuthError(f"Sign-in could not start: {_reason(flow)}")
    response = receive(flow["auth_uri"])
    try:
        result = app.acquire_token_by_auth_code_flow(flow, response)
    except ValueError as exc:
        raise AuthError("Sign-in failed: the response did not match this request") from exc
    if "access_token" not in result:
        raise AuthError(f"Sign-in failed: {_reason(result)}")
    return result


def _reason(result: dict) -> str:
    """Error code only: descriptions can include account and tenant details."""
    codes = [f"AADSTS{code}" for code in result.get("error_codes", [])]
    if not codes:
        first = str(result.get("error_description", "")).split(":", 1)[0]
        codes = [first] if first.startswith("AADSTS") and first[6:].isdigit() else []
    return " ".join([str(result.get("error", "unknown error")), *codes])


def receive_callback(
    auth_uri: str,
    *,
    port: int = REDIRECT_PORT,
    timeout: float = SIGN_IN_TIMEOUT,
    open_browser: Callable[[str], object] = webbrowser.open,
) -> dict:
    """Open the sign-in page and wait for one redirect to the local callback."""
    received: dict[str, str] = {}

    class Handler(BaseHTTPRequestHandler):
        timeout = 5  # do not let an idle connection block the wait

        def do_GET(self):
            url = urlparse(self.path)
            params = dict(parse_qsl(url.query))
            if url.path != REDIRECT_PATH or not ({"code", "error"} & params.keys()):
                self.send_error(404)
                return
            received.update(params)
            self.send_response(200)
            self.send_header("Content-Type", "text/plain; charset=utf-8")
            self.end_headers()
            self.wfile.write(b"Response received. Close this window and return to the terminal.")

        def log_message(self, *args):
            pass  # the request line contains the authorization code

    try:
        server = HTTPServer(("localhost", port), Handler)
    except OSError as exc:
        raise AuthError(f"Port {port} is in use; it is needed for the sign-in redirect") from exc
    with server:
        open_browser(auth_uri)
        deadline = time.monotonic() + timeout
        while not received:
            server.timeout = deadline - time.monotonic()
            if server.timeout <= 0:
                raise AuthError("Timed out waiting for the browser sign-in")
            server.handle_request()
    return received
