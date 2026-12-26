import json
from datetime import UTC, datetime, timedelta

import pytest
from google.auth.exceptions import RefreshError, TransportError
from google.oauth2.credentials import Credentials
from google_auth_oauthlib.flow import WSGITimeoutError
from oauthlib.oauth2 import AccessDeniedError, MismatchingStateError

from outlook2gcal.auth import AuthError, SignInRequired
from outlook2gcal.config import ConfigError, config_dir, write_private
from outlook2gcal.google_auth import get_google_token

SCOPE = "https://www.googleapis.com/auth/calendar.app.created"


def credentials(token="saved", hours=1):
    expiry = datetime.now(UTC).replace(tzinfo=None) + timedelta(hours=hours)
    return Credentials(
        token,
        refresh_token="made-up",
        client_id="client",
        client_secret="not-a-real-value",
        token_uri="https://token.example",
        scopes=[SCOPE],
        expiry=expiry,
    )


def token_path():
    return config_dir() / "google_token.json"


def save(value):
    write_private(token_path(), value.to_json())


def save_client(kind="installed"):
    write_private(config_dir() / "google_client.json", json.dumps({kind: {}}))


class FakeFlow:
    def __init__(self, result):
        self.result = result
        self.scopes = None

    def __call__(self, client, scopes):
        self.scopes = scopes
        return self

    def run_local_server(self, **kwargs):
        assert kwargs["authorization_prompt_message"] is None
        assert kwargs["timeout_seconds"]
        if isinstance(self.result, BaseException):
            raise self.result
        return self.result


def unexpected(*args):
    raise AssertionError("must not be called")


def test_valid_token_is_reused():
    save(credentials())
    assert get_google_token(refresh=unexpected, flow_factory=unexpected) == "saved"


def test_expired_token_is_refreshed_and_saved():
    save(credentials(hours=-1))

    def refresh(value):
        value.token = "refreshed"

    assert get_google_token(refresh=refresh, flow_factory=unexpected) == "refreshed"
    assert json.loads(token_path().read_text())["token"] == "refreshed"
    assert token_path().stat().st_mode & 0o777 == 0o600


def test_browser_sign_in_requests_one_scope_and_saves_token():
    save_client()
    flow = FakeFlow(credentials("new"))
    assert get_google_token(flow_factory=flow) == "new"
    assert flow.scopes == [SCOPE]
    assert token_path().stat().st_mode & 0o777 == 0o600


def test_revoked_token_needs_sign_in():
    save(credentials(hours=-1))

    def refresh(value):
        raise RefreshError("invalid_grant")

    with pytest.raises(SignInRequired):
        get_google_token(allow_browser=False, refresh=refresh, flow_factory=unexpected)
    save_client()
    assert get_google_token(refresh=refresh, flow_factory=FakeFlow(credentials("new"))) == "new"


def test_network_error_keeps_saved_token():
    save(credentials(hours=-1))
    before = token_path().read_text()

    def refresh(value):
        raise TransportError("offline")

    with pytest.raises(AuthError, match="Could not reach"):
        get_google_token(refresh=refresh, flow_factory=unexpected)
    assert token_path().read_text() == before


@pytest.mark.parametrize(
    ("failure", "message"),
    [
        (WSGITimeoutError(), "Timed out"),
        (AccessDeniedError("private detail"), "access_denied"),
        (MismatchingStateError(), "mismatching_state"),
        (Warning("Scope has changed"), "did not grant"),
        (OSError(), "local port"),
    ],
)
def test_sign_in_failures_are_clear(failure, message):
    save_client()
    with pytest.raises(AuthError, match=message) as raised:
        get_google_token(flow_factory=FakeFlow(failure))
    assert "private detail" not in str(raised.value)
    assert not token_path().exists()


def test_client_file_problems():
    with pytest.raises(ConfigError, match="Missing"):
        get_google_token()
    save_client("web")
    with pytest.raises(ConfigError, match="Desktop app"):
        get_google_token()
