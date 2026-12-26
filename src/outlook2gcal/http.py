"""HTTP requests with retries, shared by the Graph and Google clients."""

import time
from collections.abc import Callable
from datetime import UTC, datetime
from email.utils import parsedate_to_datetime

import requests

MAX_ATTEMPTS = 5
MAX_WAIT = 300
SERVER_ERRORS = {500, 502, 503, 504}
RATE_LIMIT_REASONS = {"rateLimitExceeded", "userRateLimitExceeded"}


class RequestFailed(Exception):
    """A request failed for good. The message is safe to print."""

    def __init__(self, message: str, *, status: int | None = None, reason: str | None = None):
        super().__init__(message)
        self.status = status  # None if there was no response
        self.reason = reason


def send(
    session,
    method: str,
    url: str,
    *,
    headers: dict,
    params: dict | None = None,
    json: dict | None = None,
    repeatable: bool = True,
    sleep: Callable[[float], None] = time.sleep,
) -> dict:
    """Return the decoded JSON of a successful response, or raise RequestFailed.

    Set repeatable=False for requests that must not run twice. They are still retried when
    rate limited, but not after a timeout or server error, when they may have taken effect.
    """
    for attempt in range(1, MAX_ATTEMPTS + 1):
        response = status = reason = None
        try:
            response = session.request(
                method,
                url,
                params=params,
                json=json,
                headers=headers,
                timeout=30,
                allow_redirects=False,
            )
        except (requests.ConnectionError, requests.Timeout):
            failure = "network error"
            retry = repeatable
        else:
            status = response.status_code
            if status == 204:
                return {}
            if 200 <= status < 300:
                try:
                    return response.json()
                except ValueError as exc:
                    raise RequestFailed("invalid JSON in the response", status=status) from exc
            failure = f"HTTP {status}"
            reason = _google_reason(response)
            rate_limited = status == 429 or (status == 403 and reason in RATE_LIMIT_REASONS)
            retry = rate_limited or (repeatable and status in SERVER_ERRORS)
        if not retry or attempt == MAX_ATTEMPTS:
            break
        wait = _retry_after(response)
        wait = 2 ** (attempt - 1) if wait is None else wait
        if wait > MAX_WAIT:
            failure = f"{failure}, asked to wait {wait:.0f}s; try later"
            break
        sleep(wait)
    raise RequestFailed(failure, status=status, reason=reason)


def _google_reason(response) -> str | None:
    """Google's error code. Its message is not used because it can name the project."""
    try:
        return response.json()["error"]["errors"][0]["reason"]
    except (ValueError, KeyError, IndexError, TypeError):
        return None


def _retry_after(response) -> float | None:
    """Seconds to wait. The header is either a number or an HTTP date."""
    value = response.headers.get("Retry-After") if response is not None else None
    if not value:
        return None
    if value.isdigit():
        return float(value)
    try:
        return max(0.0, (parsedate_to_datetime(value) - datetime.now(UTC)).total_seconds())
    except (TypeError, ValueError):
        return None
