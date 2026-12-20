"""Going online: the one place that opens internet connections, so every download trusts
the same certificates and every failure says why. No Qt/UI code here.

A secure (https) address is only trusted when its certificate comes from an authority the
computer trusts. Python looks for those in Windows' own store, but a fresh Windows only
fills that store as programs need certificates (a browser visiting a site does it, Python
doesn't), so on a new computer nothing can be reached. This trusts the well-known
authorities that come with the app (the certifi list) as well as Windows' own store.
"""
import logging
import socket
import ssl
import urllib.error
import urllib.request
from functools import lru_cache

from constants import APP_TITLE, APP_VERSION

log = logging.getLogger(__name__)

# What every request says it comes from.
USER_AGENT = f"{APP_TITLE}/{APP_VERSION}"


@lru_cache(maxsize=1)
def context() -> ssl.SSLContext:
    """What every connection trusts: the authorities packed with the app, and Windows' own."""
    try:
        import certifi

        trusted = ssl.create_default_context(cafile=certifi.where())
    except (ImportError, OSError):
        trusted = ssl.create_default_context()  # Only the computer's own, as before.
    trusted.load_default_certs()
    return trusted


def urlopen(request: "urllib.request.Request | str", timeout: float):
    """Opens an address, like urllib.request.urlopen, trusting the certificates above. A
    failure is written to the log with its reason before it's raised."""
    try:
        return urllib.request.urlopen(request, timeout=timeout, context=context())
    except (urllib.error.URLError, TimeoutError, ssl.SSLError) as error:
        address = request if isinstance(request, str) else request.full_url
        log.warning("Couldn't open %s: %s (%s)", address, error, reason(error) or "no reason known")
        raise


def reason(error: BaseException) -> str:
    """Why a connection failed, in a few plain words, or "" when it isn't known."""
    if isinstance(error, urllib.error.HTTPError):
        return f"the website answered {error.code} {error.reason}".strip()
    cause = getattr(error, "reason", error)  # A URLError keeps what really went wrong here.
    if isinstance(cause, ssl.SSLCertVerificationError):
        return "the computer didn't trust the website's security certificate"
    if isinstance(cause, (TimeoutError, socket.timeout)):
        return "it took too long to answer"
    if isinstance(cause, socket.gaierror):
        return "the website's name couldn't be found, so there may be no internet"
    if isinstance(cause, ConnectionRefusedError):
        return "the website refused the connection"
    if isinstance(cause, ConnectionResetError):
        return "the connection was cut off"
    return ""


def explain(error: BaseException) -> str:
    """The reason as a bracketed addition to a message: " (the computer ...)", or "" if unknown."""
    text = reason(error)
    return f" ({text})" if text else ""
