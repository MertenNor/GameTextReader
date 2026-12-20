"""Finding out whether a newer version of the app has been released. No Qt/UI code here: callers ask for the
releases and get plain data back (or an OSError saying why it couldn't be done).

The releases are read from GitHub's public list for one repository (UPDATE_REPO in constants). No key or account is
needed, and nothing about the computer is sent beyond the app's name and version in the request.
"""
import json
import logging
import re
import urllib.request
from dataclasses import dataclass

from packaging.version import InvalidVersion, Version

from constants import APP_VERSION, UPDATE_REPO
from services.system import web

log = logging.getLogger(__name__)

API_URL = "https://api.github.com/repos/{repo}/releases?per_page=20"
TIMEOUT = 10


@dataclass(frozen=True)
class Release:
    version: str  # "0.1.1", without a leading "v".
    name: str
    notes: str  # What changed, as the release's own text (Markdown).
    url: str  # The release's page.
    date: str  # "2026-11-06", or "".
    critical: bool  # Marked "[critical]" in its title: an update that should not be put off.
    exe_name: str = ""  # The program file attached to the release (the built .exe), or "" when there is none.
    exe_url: str = ""
    exe_size: int = 0
    exe_sha256: str = ""  # Its SHA-256 (lowercase hex), from the release's notes or GitHub's own record of the file; "" when not said.


@dataclass(frozen=True)
class UpdateResult:
    releases: list[Release]  # Newest first.
    newest: Release | None  # The newest release, or None when there is none yet.
    is_outdated: bool  # Whether a newer version than this one has been released.
    is_critical: bool  # Whether any release newer than this version is marked critical.


def parse_version(text: str) -> Version | None:
    """"v0.1.1" or "0.1.1" as a version, or None when it isn't one."""
    try:
        return Version(text.strip().lstrip("vV"))
    except InvalidVersion:
        return None


_SHA256 = re.compile(r"(?<![0-9a-fA-F])[0-9a-fA-F]{64}(?![0-9a-fA-F])")


def sha256_in_notes(notes: str, file_name: str) -> str:
    """The SHA-256 the release notes give for the program file ("" when there is none): the 64 letters on the line that names the
    file, or else on a line that says SHA-256."""
    lines = notes.splitlines()
    for wanted in ([line for line in lines if file_name and file_name.lower() in line.lower()],
                   [line for line in lines if re.search(r"sha-?256", line, re.IGNORECASE)]):
        for line in wanted:
            found = _SHA256.search(line)
            if found:
                return found.group(0).lower()
    return ""


def _exe_asset(item: dict) -> tuple[str, str, int, str]:
    """(name, address, size, sha256) of the .exe attached to a release, or empty values."""
    for asset in item.get("assets") or []:
        if isinstance(asset, dict) and str(asset.get("name") or "").lower().endswith(".exe") and asset.get("browser_download_url"):
            digest = str(asset.get("digest") or "")
            sha = digest.split(":", 1)[1].lower() if digest.lower().startswith("sha256:") and _SHA256.fullmatch(digest.split(":", 1)[1]) else ""
            size = asset.get("size")
            return str(asset["name"]), str(asset["browser_download_url"]), size if isinstance(size, int) else 0, sha
    return "", "", 0, ""


def releases(repo: str = UPDATE_REPO) -> list[Release]:
    """The published releases of a repository, newest first. Drafts and pre-releases are left out. Raises OSError
    when the list can't be read."""
    request = urllib.request.Request(
        API_URL.format(repo=repo),
        headers={"Accept": "application/vnd.github+json", "User-Agent": web.USER_AGENT},
    )
    try:
        with web.urlopen(request, TIMEOUT) as response:
            data = json.load(response)
    except ValueError as error:
        raise OSError("GitHub's answer could not be read") from error
    if not isinstance(data, list):
        raise OSError("GitHub's answer was not a list of releases")
    found = []
    for item in data:
        if not isinstance(item, dict) or item.get("draft") or item.get("prerelease"):
            continue
        tag = str(item.get("tag_name") or "")
        version = parse_version(tag)
        if version is None:
            continue
        exe = _exe_asset(item)
        notes = str(item.get("body") or "").strip()
        found.append((version, Release(
            version=str(version),
            name=str(item.get("name") or tag),
            notes=str(item.get("body") or "").strip(),
            url=str(item.get("html_url") or ""),
            date=str(item.get("published_at") or "")[:10],
            critical="[critical]" in str(item.get("name") or tag).lower(),
            exe_name=exe[0], exe_url=exe[1], exe_size=exe[2], exe_sha256=exe[3] or sha256_in_notes(notes, exe[0]),
        )))
    found.sort(key=lambda pair: pair[0], reverse=True)
    return [release for _version, release in found]


def check(repo: str = UPDATE_REPO, current: str = APP_VERSION) -> UpdateResult:
    """Looks at the releases and says whether this version is behind. Raises OSError when it can't be done."""
    listed = releases(repo)
    newest = listed[0] if listed else None
    mine, latest = parse_version(current), parse_version(newest.version) if newest else None
    outdated = bool(mine is not None and latest is not None and latest > mine)
    newer = [release for release in listed if (parse_version(release.version) or mine) > mine] if mine is not None else []
    log.info("Update check: this is %s, the newest release is %s", current, newest.version if newest else "none")
    return UpdateResult(listed, newest, outdated, outdated and any(release.critical for release in newer))
