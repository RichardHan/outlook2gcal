import pytest


@pytest.fixture(autouse=True)
def home(tmp_path, monkeypatch):
    """Point every test at an empty home so real credentials are never read."""
    monkeypatch.setenv("HOME", str(tmp_path))
    for key in ("MS_TENANT_ID", "MS_CLIENT_ID", "MS_CLIENT_SECRET", "OUTLOOK2GCAL_MODE"):
        monkeypatch.delenv(key, raising=False)
    return tmp_path
