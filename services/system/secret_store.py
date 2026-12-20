"""Secrets, like the key for an online service, kept apart from the app's settings and
layouts so they can't be shared by accident. No Qt/UI code here: callers get, set and
delete a secret by name.

On Windows they are kept in Windows' own Credential Manager, under this app's name. On
other systems they are kept in a file in the app's data folder that only its owner can read.
"""
import json
import logging
import os
import sys

from constants import APP_DOCUMENTS_DIR, APP_TITLE

_FALLBACK_FILE = os.path.join(APP_DOCUMENTS_DIR, "secrets.json")
# The error Windows gives for a credential that isn't there.
_NOT_FOUND = 1168


def _target(name: str) -> str:
    return f"{APP_TITLE}/{name}"


def get(name: str) -> str | None:
    if sys.platform == "win32":
        import win32cred
        import pywintypes

        try:
            credential = win32cred.CredRead(_target(name), win32cred.CRED_TYPE_GENERIC)
        except pywintypes.error as error:
            if error.winerror == _NOT_FOUND:
                return None
            raise OSError(f"Couldn't read from Windows' credential store: {error.strerror}") from error
        except ImportError as error:
            # A part of pywin32 is missing from this build: not having the key is better than not starting at all.
            logging.error("Couldn't read the saved key %s: %s", name, error)
            return None
        blob = credential["CredentialBlob"]
        return blob.decode("utf-16-le") if isinstance(blob, bytes) else str(blob)
    return _read_file().get(name)


def set(name: str, value: str) -> None:  # noqa: A001 - reads naturally as secret_store.set
    if sys.platform == "win32":
        import win32cred
        import pywintypes

        try:
            win32cred.CredWrite(
                {
                    "Type": win32cred.CRED_TYPE_GENERIC,
                    "TargetName": _target(name),
                    "UserName": name,
                    "CredentialBlob": value,
                    "Persist": win32cred.CRED_PERSIST_LOCAL_MACHINE,
                },
                0,
            )
        except pywintypes.error as error:
            raise OSError(f"Couldn't save to Windows' credential store: {error.strerror}") from error
        return
    secrets = _read_file()
    secrets[name] = value
    _write_file(secrets)


def delete(name: str) -> None:
    if sys.platform == "win32":
        import win32cred
        import pywintypes

        try:
            win32cred.CredDelete(_target(name), win32cred.CRED_TYPE_GENERIC)
        except pywintypes.error as error:
            if error.winerror != _NOT_FOUND:
                raise OSError(f"Couldn't remove from Windows' credential store: {error.strerror}") from error
        return
    secrets = _read_file()
    if secrets.pop(name, None) is not None:
        _write_file(secrets)


def _read_file() -> dict:
    try:
        with open(_FALLBACK_FILE, encoding="utf-8") as handle:
            data = json.load(handle)
    except (OSError, ValueError):
        return {}
    return data if isinstance(data, dict) else {}


def _write_file(secrets: dict) -> None:
    os.makedirs(os.path.dirname(_FALLBACK_FILE), exist_ok=True)
    # Made readable by its owner only before anything is put in it.
    descriptor = os.open(_FALLBACK_FILE, os.O_WRONLY | os.O_CREAT | os.O_TRUNC, 0o600)
    with os.fdopen(descriptor, "w", encoding="utf-8") as handle:
        json.dump(secrets, handle)
