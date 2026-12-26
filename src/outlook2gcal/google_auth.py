"""Google sign-in: saved token first, browser only when needed."""

import json
from collections.abc import Callable

import requests
from google.auth.exceptions import GoogleAuthError, RefreshError
from google.auth.transport.requests import Request
from google.oauth2.credentials import Credentials
from google_auth_oauthlib.flow import InstalledAppFlow, WSGITimeoutError
from oauthlib.oauth2 import OAuth2Error

from .auth import SIGN_IN_TIMEOUT, AuthError, SignInRequired
from .config import ConfigError, config_dir, read_private, write_private

# Only calendars this app creates, and their events. Other calendars are out of reach.
SCOPES = ["https://www.googleapis.com/auth/calendar.app.created"]


def _refresh(credentials: Credentials) -> None:
    credentials.refresh(Request())


def get_google_token(
    *,
    allow_browser: bool = True,
    refresh: Callable[[Credentials], None] = _refresh,
    flow_factory: Callable = InstalledAppFlow.from_client_config,
) -> str:
    """Return a Google access token."""
    path = config_dir() / "google_token.json"
    credentials = _load(read_private(path))
    if credentials and not credentials.valid:
        try:
            refresh(credentials)
            write_private(path, credentials.to_json())
        except RefreshError as exc:
            if exc.retryable:
                raise AuthError("Google sign-in is temporarily unavailable; try later") from None
            credentials = None  # expired or revoked: sign in again
        except GoogleAuthError:
            raise AuthError("Could not reach the Google sign-in service") from None
    if not credentials:
        if not allow_browser:
            raise SignInRequired("Google sign-in needed. Run: outlook2gcal setup-google")
        credentials = _browser_sign_in(flow_factory)
        write_private(path, credentials.to_json())
    return credentials.token


def _load(stored: str | None) -> Credentials | None:
    if not stored:
        return None
    try:
        return Credentials.from_authorized_user_info(json.loads(stored), SCOPES)
    except ValueError:
        return None  # damaged file: sign in again


def _browser_sign_in(flow_factory: Callable) -> Credentials:
    path = config_dir() / "google_client.json"
    stored = read_private(path)
    if not stored:
        raise ConfigError(f"Missing {path}. See docs/google-setup.md")
    try:
        client = json.loads(stored)
        if "installed" not in client:
            raise ValueError
        flow = flow_factory(client, SCOPES)
    except (ValueError, TypeError):
        raise ConfigError(f"{path} is not a Desktop app OAuth client") from None
    try:
        # The default prompt prints a URL that contains the client ID.
        credentials = flow.run_local_server(
            port=0,
            timeout_seconds=SIGN_IN_TIMEOUT,
            authorization_prompt_message=None,
            success_message="Response received. Close this window and return to the terminal.",
            prompt="consent",
        )
    except WSGITimeoutError:
        raise AuthError("Timed out waiting for the Google sign-in") from None
    except OAuth2Error as exc:
        raise AuthError(f"Google sign-in failed: {exc.error}") from None
    except Warning:  # oauthlib raises this when the granted scopes differ
        raise AuthError("Google did not grant the requested calendar permission") from None
    except (requests.RequestException, GoogleAuthError):
        raise AuthError("Could not reach the Google sign-in service") from None
    except OSError:
        raise AuthError("Could not open a local port for the Google sign-in") from None
    if not credentials.refresh_token:
        raise AuthError("Google did not return a refresh token; try again")
    return credentials
