import stat

import pytest

from outlook2gcal.config import (
    ConfigError,
    config_dir,
    load_microsoft_config,
    read_private,
    write_private,
)

EXAMPLE = "# comment\nMS_TENANT_ID=tenant\nMS_CLIENT_ID='client'\nMS_CLIENT_SECRET=a=b\n"


def test_private_files_have_private_modes():
    path = config_dir() / "config.env"
    write_private(path, "one")
    write_private(path, "two")
    assert path.read_text() == "two"
    assert stat.S_IMODE(path.stat().st_mode) == 0o600
    assert stat.S_IMODE(path.parent.stat().st_mode) == 0o700
    assert [p.name for p in path.parent.iterdir()] == ["config.env"]


def test_load_from_file_with_environment_override():
    write_private(config_dir() / "config.env", EXAMPLE)
    config = load_microsoft_config({"MS_TENANT_ID": "other"})
    assert (config.tenant_id, config.client_id, config.client_secret) == ("other", "client", "a=b")
    assert "a=b" not in repr(config)


def test_missing_values_are_named():
    with pytest.raises(ConfigError, match="MS_CLIENT_ID, MS_CLIENT_SECRET"):
        load_microsoft_config({"MS_TENANT_ID": "tenant"})


def test_readable_by_others_is_refused():
    path = config_dir() / "config.env"
    write_private(path, EXAMPLE)
    path.chmod(0o644)
    with pytest.raises(ConfigError, match="chmod 600"):
        read_private(path)
