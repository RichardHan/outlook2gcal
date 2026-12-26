"""Settings and private files, all kept outside the repo."""

import fcntl
import os
import tempfile
from collections.abc import Iterator, Mapping
from contextlib import contextmanager
from dataclasses import dataclass, field
from pathlib import Path

MODE_KEY = "OUTLOOK2GCAL_MODE"
BUSY, TITLE, FULL = MODES = ("busy", "title", "full")
KEYS = ("MS_TENANT_ID", "MS_CLIENT_ID", "MS_CLIENT_SECRET")


class ConfigError(Exception):
    """The configuration is missing or unsafe."""


def config_dir() -> Path:
    return Path.home() / ".config" / "outlook2gcal"


@dataclass(frozen=True)
class MicrosoftConfig:
    tenant_id: str
    client_id: str
    client_secret: str = field(repr=False)


def write_private(path: Path, text: str) -> None:
    """Atomically write a file that only the current user can read."""
    path.parent.mkdir(mode=0o700, parents=True, exist_ok=True)
    # mkstemp creates the file with mode 0600, so it is never readable by others.
    fd, tmp = tempfile.mkstemp(dir=path.parent, prefix=f".{path.name}.")
    try:
        with os.fdopen(fd, "w", encoding="utf-8") as f:
            f.write(text)
        os.replace(tmp, path)
    except BaseException:
        Path(tmp).unlink(missing_ok=True)
        raise


def read_private(path: Path) -> str | None:
    """Read a private file. Return None if absent, refuse it if others can access it."""
    try:
        mode = path.stat().st_mode
    except FileNotFoundError:
        return None
    if mode & 0o077:
        raise ConfigError(f"{path} is accessible by other users. Run: chmod 600 {path}")
    return path.read_text(encoding="utf-8")


class AlreadyRunning(Exception):
    """Another sync holds the lock."""


@contextmanager
def sync_lock() -> Iterator[None]:
    """Allow one sync at a time. The system releases the lock even after a crash."""
    path = config_dir() / "sync.lock"
    path.parent.mkdir(mode=0o700, parents=True, exist_ok=True)
    with os.fdopen(os.open(path, os.O_RDWR | os.O_CREAT, 0o600), "w") as f:
        try:
            fcntl.flock(f, fcntl.LOCK_EX | fcntl.LOCK_NB)
        except BlockingIOError:
            raise AlreadyRunning("Another sync is running") from None
        yield


def _parse_env(text: str) -> dict[str, str]:
    values = {}
    for line in text.splitlines():
        line = line.strip()
        if line and not line.startswith("#") and "=" in line:
            key, value = line.split("=", 1)
            values[key.strip()] = value.strip().strip("'\"")
    return values


def _setting(key: str, environ: Mapping[str, str] | None = None) -> str | None:
    environ = os.environ if environ is None else environ
    return environ.get(key) or _parse_env(read_private(config_dir() / "config.env") or "").get(key)


def load_mode() -> str:
    """What to copy. The default, busy, copies times only."""
    mode = _setting(MODE_KEY) or BUSY
    if mode not in MODES:
        raise ConfigError(f"{MODE_KEY} must be one of: {', '.join(MODES)}")
    return mode


def load_microsoft_config(environ: Mapping[str, str] | None = None) -> MicrosoftConfig:
    """Load credentials. Environment variables win over config.env."""
    values = {key: _setting(key, environ) for key in KEYS}
    missing = [key for key, value in values.items() if not value]
    if missing:
        path = config_dir() / "config.env"
        raise ConfigError(f"Missing {', '.join(missing)}. Set them in {path}")
    return MicrosoftConfig(*(values[key] for key in KEYS))
