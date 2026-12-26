import socket
import threading
import urllib.error
import urllib.request

import pytest
import requests

from outlook2gcal import auth
from outlook2gcal.config import MicrosoftConfig, config_dir

CONFIG = MicrosoftConfig("tenant", "client", "not-a-real-value")


class FakeApp:
    def __init__(self, silent=None, code_result=None):
        self.silent = silent
        self.code_result = code_result
        self.scopes = []

    def __call__(self, client_id, *, token_cache, **kwargs):
        self.cache = token_cache
        return self

    def get_accounts(self):
        return [{"home_account_id": "someone"}] if self.silent else []

    def acquire_token_silent(self, scopes, account):
        self.scopes.append(scopes)
        return self.silent

    def initiate_auth_code_flow(self, scopes, redirect_uri):
        self.scopes.append(scopes)
        assert redirect_uri == "http://localhost:5050/auth/callback"
        return {"auth_uri": "https://login.example/authorize"}

    def acquire_token_by_auth_code_flow(self, flow, response):
        self.cache.has_state_changed = True
        return self.code_result


def no_browser(uri):
    raise AssertionError("browser must not open")


def test_cached_token_does_not_open_browser():
    app = FakeApp(silent={"access_token": "cached"})
    assert auth.get_token(CONFIG, app_factory=app, receive=no_browser) == "cached"
    assert app.scopes == [["https://graph.microsoft.com/Calendars.Read"]]


def test_browser_sign_in_saves_private_cache():
    app = FakeApp(code_result={"access_token": "new"})
    assert auth.get_token(CONFIG, app_factory=app, receive=lambda uri: {"code": "x"}) == "new"
    assert app.scopes == [["https://graph.microsoft.com/Calendars.Read"]]
    assert (config_dir() / "ms_token_cache.json").stat().st_mode & 0o777 == 0o600


def test_no_browser_raises_sign_in_required():
    with pytest.raises(auth.SignInRequired):
        auth.get_token(CONFIG, allow_browser=False, app_factory=FakeApp(), receive=no_browser)


def test_failure_shows_code_but_not_description():
    failure = {
        "error": "invalid_grant",
        "error_description": "AADSTS65001: user@example.com has not consented",
    }
    with pytest.raises(auth.AuthError) as error:
        auth.get_token(CONFIG, app_factory=FakeApp(code_result=failure), receive=lambda uri: {})
    assert "AADSTS65001" in str(error.value)
    assert "example.com" not in str(error.value)


def test_network_error_hides_tenant():
    def offline(*args, **kwargs):
        raise requests.ConnectionError("https://login.example/tenant")

    with pytest.raises(auth.AuthError) as error:
        auth.get_token(CONFIG, app_factory=offline)
    assert "tenant" not in str(error.value)


def test_wrong_tenant_is_a_clear_error():
    def reject(*args, **kwargs):
        raise ValueError("Unable to get authority configuration for https://login.example/tenant")

    with pytest.raises(auth.AuthError, match="Check MS_TENANT_ID") as error:
        auth.get_token(CONFIG, app_factory=reject)
    assert "login.example" not in str(error.value)


def free_port():
    with socket.socket() as s:
        s.bind(("localhost", 0))
        return s.getsockname()[1]


def test_callback_ignores_other_requests():
    port = free_port()

    def visit(uri):
        def run():
            for path in ("/favicon.ico", "/auth/callback", "/auth/callback?code=abc&state=xyz"):
                try:
                    urllib.request.urlopen(f"http://localhost:{port}{path}").read()  # noqa: S310
                except urllib.error.HTTPError:
                    pass

        threading.Thread(target=run, daemon=True).start()

    params = auth.receive_callback("unused", port=port, timeout=10, open_browser=visit)
    assert params == {"code": "abc", "state": "xyz"}


def test_callback_times_out():
    with pytest.raises(auth.AuthError, match="Timed out"):
        auth.receive_callback(
            "unused", port=free_port(), timeout=0.05, open_browser=lambda uri: None
        )
