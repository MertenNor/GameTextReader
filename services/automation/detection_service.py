"""Detection Areas: watch a spot on screen for a picture, and when the screen matches it,
read something. No Qt/UI code here: the caller hands DetectionMonitor
plain functions to capture the screen, to check an image for text, and to
be told when a detection area fires (and what it currently sees).

Each layout has its own detection areas, saved inside the layout file with
their pictures included (as PNG text), so there's no separate folder.
"""
import base64
import binascii
import io
import logging
import os
import re
import threading
import time
from collections.abc import Callable
from dataclasses import dataclass, field

import numpy as np
from PIL import Image

MATCH_PERCENT_DEFAULT = 80
# Pictures are saved at most this big (longest side). Matching compares
# them at COMPARE_SIZE anyway, so this keeps layout files small without
# changing how well they match.
SAVED_PICTURE_SIZE = 256
# A picture in a layout file larger than either of these is refused
# rather than loaded: a layout from someone else could otherwise hold a
# tiny file claiming a gigantic image, built to use up all memory.
MAX_PICTURE_TEXT = 2_000_000
# Counted in pixels rather than by the longest side, so a wide but normal
# picture (three monitors side by side are 5760 pixels wide) isn't flagged.
# 16 million pixels is 4 times a 4K screen; a picture bomb claims far more.
MAX_PICTURE_PIXELS = 16_000_000
# Mark, during a previous-version import, a picture that was refused and
# the file it's in. Never saved.
REFUSED_KEY = "_refused_picture"
REFUSED_FILE_KEY = "_refused_picture_file"
WAIT_MS_DEFAULT = 500
# How often monitoring looks at every detection area.
CHECK_INTERVAL_SECONDS = 0.15
# Pictures are compared at this size (longest side), which is plenty to
# tell one picture from another and keeps checking cheap.
COMPARE_SIZE = 64
# While a detection area matches but has no text yet, the text is looked for again after this long, not at every look
# (reading text is far slower than comparing pictures).
TEXT_RECHECK_SECONDS = 1.0
# Pictures are compared after evening out their brightness and contrast;
# this average difference (in those evened-out units) counts as 0%. Two
# unrelated pictures land around 1.1.
_NO_MATCH_DIFFERENCE = 0.8
# The overall color may shift this much (distance between the average
# colors, 0-255 scale) without counting against a match, e.g. a scene
# getting brighter; from there to _COLOR_CHANGE_NONE the match drops to 0%.
_COLOR_CHANGE_ALLOWED = 40.0
_COLOR_CHANGE_NONE = 120.0
# Below this spread (0-255 scale) a picture counts as flat (one color), so
# its tiny noise isn't blown up into a pattern when evening it out.
_FLAT_SPREAD = 12.0


COLOR_TOLERANCE_DEFAULT = 10
# A text color counts as seen when at least this many pixels (or this share of the picture, whichever is more) are
# close to it.
MIN_COLOR_PIXELS = 6
MIN_COLOR_SHARE = 0.002


def _valid_color(value) -> str:
    """"#RRGGBB" for a good color, else "" (any color)."""
    text = str(value or "").strip()
    return text.upper() if re.fullmatch(r"#[0-9a-fA-F]{6}", text) else ""


def color_present(image: Image.Image, color: str, tolerance: int) -> bool:
    """Whether the picture has pixels of this color ("#RRGGBB"). tolerance is 0 to 100 percent: how far each pixel's
    color may be from it (the three channels together)."""
    color = _valid_color(color)
    if not color:
        return True
    target = np.array([int(color[i:i + 2], 16) for i in (1, 3, 5)], dtype=np.int16)
    pixels = np.asarray(image.convert("RGB"), dtype=np.int16)
    limit = round(max(0, min(100, tolerance)) * 2.55 * 3)
    close = int((np.abs(pixels - target).sum(axis=2) <= limit).sum())
    return close >= max(MIN_COLOR_PIXELS, int(pixels.shape[0] * pixels.shape[1] * MIN_COLOR_SHARE))


@dataclass
class DetectionArea:
    name: str
    # (left, top, right, bottom) in desktop coordinates, or None if not set.
    region: tuple[int, int, int, int] | None = None
    # The picture to look for, as PNG bytes in base64 text ("" if none).
    picture_data: str = ""
    # Name of what to read when it matches: a Read Area, Quick Read
    # Area, Area Combo or another detection area.
    target: str = ""
    match_percent: int = MATCH_PERCENT_DEFAULT
    wait_ms: int = 0
    # Only fire when OCR also finds some text in the detection area.
    only_if_text: bool = False
    # With only_if_text: the text must be this color ("#RRGGBB"; "" means any color), within color_tolerance
    # (0 to 100 percent, how far a pixel's color may be from it).
    text_color: str = ""
    color_tolerance: int = COLOR_TOLERANCE_DEFAULT
    # Off: the monitor leaves it alone (nothing is deleted).
    enabled: bool = True
    # After it fires, it doesn't fire again for this many seconds, even if the picture goes away and comes back.
    cooldown_seconds: int = 0
    # Only watch while the program chosen for monitoring is the one in front.
    only_when_in_front: bool = False
    # On: it triggers once each time the screen matches the picture, and again only after the match has dropped below the match
    # percent and come back. Off: it can trigger again while the picture is still showing (after its wait, and the
    # time it doesn't trigger again for).
    again_only_after_gone: bool = True
    _picture: Image.Image | None = field(default=None, repr=False, compare=False)
    # Why its saved picture was refused when loading ("" if it wasn't). A
    # refused picture is never loaded, but stays saved until deleted (see
    # delete_refused_picture), in case it was refused by mistake.
    picture_problem: str = field(default="", repr=False, compare=False)
    # A previous version's refused picture file, if that's where it is.
    refused_file: str = field(default="", repr=False, compare=False)

    @property
    def picture(self) -> Image.Image | None:
        if self._picture is None and self.picture_data and not self.picture_problem:
            self._picture, self.picture_problem = _load_picture(self.picture_data)
            if self._picture is None:
                logging.warning(f"{self.name}: picture not loaded, {self.picture_problem}")
        return self._picture

    def delete_refused_picture(self) -> None:
        """Delete a refused picture for good: from the layout (saved next
        time it's saved) or, for a previous version's layout, its file."""
        if self.refused_file:
            try:
                os.remove(self.refused_file)
                logging.warning(f"{self.name}: deleted the refused picture {self.refused_file}")
            except OSError as error:
                logging.warning(f"{self.name}: couldn't delete {self.refused_file}: {error}")
        self.picture_data = ""
        self.picture_problem = ""
        self.refused_file = ""

    def set_picture(self, region: tuple[int, int, int, int], image: Image.Image) -> None:
        self.region = region
        self.picture_problem = ""
        self.refused_file = ""
        picture = image.convert("RGB")
        picture.thumbnail((SAVED_PICTURE_SIZE, SAVED_PICTURE_SIZE))
        self._picture = picture
        buffer = io.BytesIO()
        picture.save(buffer, "PNG", optimize=True)
        self.picture_data = base64.b64encode(buffer.getvalue()).decode("ascii")

    @property
    def is_set(self) -> bool:
        return self.region is not None and self.picture is not None

    def to_dict(self) -> dict:
        return {
            "name": self.name,
            "region": list(self.region) if self.region else None,
            "picture": self.picture_data,
            "target": self.target,
            "match_percent": self.match_percent,
            "wait_ms": self.wait_ms,
            "only_if_text": self.only_if_text,
            "text_color": self.text_color,
            "color_tolerance": self.color_tolerance,
            "enabled": self.enabled,
            "cooldown_seconds": self.cooldown_seconds,
            "only_when_in_front": self.only_when_in_front,
            "again_only_after_gone": self.again_only_after_gone,
        }

    @classmethod
    def from_dict(cls, data: dict) -> "DetectionArea":
        region = data.get("region")
        return cls(
            name=str(data.get("name", "")),
            region=tuple(int(v) for v in region) if region and len(region) == 4 else None,
            picture_data=str(data.get("picture") or ""),
            target=str(data.get("target", "")),
            match_percent=max(1, min(100, int(data.get("match_percent", MATCH_PERCENT_DEFAULT)))),
            wait_ms=max(0, int(data.get("wait_ms", 0))),
            only_if_text=bool(data.get("only_if_text", False)),
            text_color=_valid_color(data.get("text_color")),
            color_tolerance=max(0, min(100, int(data.get("color_tolerance", COLOR_TOLERANCE_DEFAULT)))),
            enabled=bool(data.get("enabled", True)),
            cooldown_seconds=max(0, min(86_400, int(data.get("cooldown_seconds", 0)))),
            only_when_in_front=bool(data.get("only_when_in_front", False)),
            again_only_after_gone=bool(data.get("again_only_after_gone", True)),
            # Set by a previous-version import that refused its picture.
            picture_problem=str(data.get(REFUSED_KEY, "")),
            refused_file=str(data.get(REFUSED_FILE_KEY, "")),
        )


def _load_picture(data: str) -> tuple[Image.Image | None, str]:
    """A saved picture, checked before it's built: PNG only, and not too
    big. Returns (picture, "") or (None, why it was refused)."""
    if len(data) > MAX_PICTURE_TEXT:
        return None, "the saved picture is far too large"
    try:
        image = Image.open(io.BytesIO(base64.b64decode(data, validate=True)), formats=["PNG"])
        # Opening only reads the header, so the claimed size is checked
        # before the image is actually built in memory.
        if image.width * image.height > MAX_PICTURE_PIXELS:
            return None, f"it claims to be {image.width} by {image.height} pixels"
        return image.convert("RGB"), ""
    except Image.DecompressionBombError:
        return None, "it claims to be far too many pixels"
    except (OSError, ValueError, binascii.Error):
        return None, "it isn't a readable PNG picture"


# The match is shown in whole percents ("100%"), so 99.6 counts as 100. And once a picture matches it stays matched until it
# falls a little below, so one that hovers right at the percent needed doesn't flicker between matching and not (and
# fire again each time it comes back).
MATCH_ROUNDING = 0.5
MATCH_HOLD = 3.0


def reaches(percent: float, needed: int, holding: bool = False) -> bool:
    """Whether a match of `percent` reaches the `needed` percent. holding: it matched a moment ago."""
    return percent + (MATCH_HOLD if holding else MATCH_ROUNDING) >= needed


def match_percent(reference: Image.Image, current: Image.Image) -> float:
    """How alike two pictures are, 0-100. A change in brightness or
    contrast barely counts; a different picture does."""
    a = _comparable(reference)
    b = _comparable(current.resize(reference.size) if current.size != reference.size else current)
    spread = max(a.std(), b.std(), _FLAT_SPREAD)
    difference = float(np.mean(np.abs(_evened(a, spread) - _evened(b, spread))))
    shape_match = max(0.0, 1.0 - difference / _NO_MATCH_DIFFERENCE)
    # The above ignores color, so a blue bar turning red would still match.
    color_change = float(np.linalg.norm(_average_color(reference) - _average_color(current)))
    color_match = 1.0 - min(1.0, max(0.0, color_change - _COLOR_CHANGE_ALLOWED) / (_COLOR_CHANGE_NONE - _COLOR_CHANGE_ALLOWED))
    return 100.0 * shape_match * color_match


def _average_color(image: Image.Image) -> np.ndarray:
    return np.asarray(image.convert("RGB").resize((8, 8)), dtype=np.float32).reshape(-1, 3).mean(axis=0)


def _evened(picture: np.ndarray, shared_spread: float) -> np.ndarray:
    # Each picture's own spread, unless it's flat: then the shared one, so
    # a flat picture stays flat instead of its noise being magnified.
    spread = picture.std() if picture.std() >= _FLAT_SPREAD else shared_spread
    return (picture - picture.mean()) / spread


def _comparable(image: Image.Image) -> np.ndarray:
    gray = image.convert("L")
    scale = COMPARE_SIZE / max(gray.size)
    if scale < 1:
        gray = gray.resize((max(1, round(gray.width * scale)), max(1, round(gray.height * scale))))
    return np.asarray(gray, dtype=np.float32)


class DetectionMonitor:
    """Checks every detection area on a background thread.

    detections(): the current list (read fresh every round).
    capture(region): a screenshot of region.
    has_text(image): whether OCR finds any text in image.
    on_fire(detection): it matched (and waited, and had text if needed).
    on_status(detection, percent, waited, text_found): what it matches right
        now (None when not checked), how far along the wait before reading is,
        0.0 to 1.0 (None while the picture isn't showing), and whether there
        is text in it (None when not looked at: only asked for once the wait
        is over, and only for an area that needs text).
    The last two are called on the monitor's own thread.
    """

    def __init__(
        self,
        detections: Callable[[], list[DetectionArea]],
        capture: Callable[[tuple[int, int, int, int]], Image.Image],
        has_text: Callable[[Image.Image], bool],
        on_fire: Callable[[DetectionArea], None],
        on_status: Callable[[DetectionArea, float | None, float | None, bool | None], None],
        is_allowed: Callable[[DetectionArea], bool] = lambda detection: True,
    ) -> None:
        # is_allowed(detection): whether it may be looked at now (see only_when_in_front).
        self._is_allowed = is_allowed
        self._last_fired: dict[int, float] = {}
        self._detections = detections
        self._capture = capture
        self._has_text = has_text
        self._on_fire = on_fire
        self._on_status = on_status
        self._thread: threading.Thread | None = None
        # One flag for each run of the thread, so a run that is slow to stop can't be restarted by the next start.
        self._stop_event = threading.Event()
        # Per detection area (by id): when its picture showed up (None if
        # not showing), and whether it already fired for this showing.
        self._shown_since: dict[int, float | None] = {}
        self._fired: dict[int, bool] = {}
        # When the text of each detection area was last looked for, and what was found.
        self._text_checked: dict[int, tuple[float, bool]] = {}

    @property
    def is_running(self) -> bool:
        return self._thread is not None and self._thread.is_alive()

    def start(self) -> None:
        if self.is_running:
            return
        self._stop_event = threading.Event()
        self._shown_since.clear()
        self._fired.clear()
        self._text_checked.clear()
        self._last_fired.clear()
        self._thread = threading.Thread(target=self._loop, args=(self._stop_event,), name="DetectionMonitor", daemon=True)
        self._thread.start()

    def stop(self) -> None:
        self._stop_event.set()
        thread, self._thread = self._thread, None
        if thread is not None and thread is not threading.current_thread():
            # Let a check already underway finish first, so nothing is
            # reported after stopping (or while the app is closing).
            thread.join(timeout=2)
        for detection in self._detections():
            self._on_status(detection, None, None, None)

    def forget(self, detection: DetectionArea) -> None:
        """Forgets what was seen of a detection area, so it starts looking fresh (e.g. it was just enabled)."""
        key = id(detection)
        for table in (self._shown_since, self._fired, self._text_checked, self._last_fired):
            table.pop(key, None)

    def check_now(self, detection: DetectionArea) -> None:
        """Fire right away if the picture is there now (e.g. a combo step
        or another detection area asked for it). Runs on its own thread."""
        threading.Thread(target=self._check_now, args=(detection,), daemon=True).start()

    def _cooling_down(self, detection: DetectionArea) -> bool:
        last = self._last_fired.get(id(detection))
        # With "trigger again only after it is gone" off it could otherwise trigger at every look (several times a
        # second), so at least a second goes between two triggers.
        seconds = detection.cooldown_seconds or (0 if detection.again_only_after_gone else 1)
        return bool(seconds) and last is not None and time.monotonic() - last < seconds

    def _check_now(self, detection: DetectionArea) -> None:
        if not detection.enabled or self._cooling_down(detection):
            return
        image = self._safe_capture(detection)
        if image is None or not reaches(match_percent(detection.picture, image), detection.match_percent):
            return
        if not detection.only_if_text or self._text_present(detection, image):
            self._last_fired[id(detection)] = time.monotonic()
            self._on_fire(detection)

    def _loop(self, stop: threading.Event) -> None:
        while not stop.is_set():
            for detection in list(self._detections()):
                if stop.is_set():
                    break
                if not detection.enabled or not self._is_allowed(detection):
                    # Left alone: its lights go grey, and a showing that began meanwhile counts as new.
                    self._shown_since[id(detection)] = None
                    self._fired[id(detection)] = False
                    self._on_status(detection, None, None, None)
                    continue
                self._check(detection, stop)
            stop.wait(CHECK_INTERVAL_SECONDS)

    def _check(self, detection: DetectionArea, stop: threading.Event) -> None:
        key = id(detection)
        image = self._safe_capture(detection)
        if image is None:
            if not stop.is_set():
                self._on_status(detection, None, None, None)
            return
        percent = match_percent(detection.picture, image)
        if stop.is_set():
            return

        if not reaches(percent, detection.match_percent, holding=self._shown_since.get(key) is not None):
            # Gone: the next time it matches counts as new.
            self._shown_since[key] = None
            self._fired[key] = False
            self._text_checked.pop(key, None)
            self._on_status(detection, percent, None, None)
            return
        now = time.monotonic()
        if self._shown_since.get(key) is None:
            if detection.only_if_text and not self._text_in(detection, image, now):
                # The wait counts only while there is text: it has not started until text is found.
                if stop.is_set():
                    return
                self._on_status(detection, percent, None, False)
                return
            self._shown_since[key] = now
        if self._fired.get(key) and detection.again_only_after_gone:
            # Already fired for this showing; it fires again only once the
            # picture has gone away and come back.
            self._on_status(detection, percent, 1.0, True if detection.only_if_text else None)
            return
        waited_ms = (now - self._shown_since[key]) * 1000
        waited = min(1.0, waited_ms / detection.wait_ms) if detection.wait_ms > 0 else 1.0
        if waited < 1.0:
            self._on_status(detection, percent, waited, None)
            return
        if self._cooling_down(detection):
            self._on_status(detection, percent, waited, None)
            return  # Just fired: it waits before it may fire again.
        text_found = self._text_in(detection, image, now) if detection.only_if_text else None
        if stop.is_set():
            return
        self._on_status(detection, percent, waited, text_found)
        if text_found is False:
            # The text went away while it waited: the wait starts over once text is found again.
            self._shown_since[key] = None
            return
        self._fired[key] = True
        self._last_fired[key] = time.monotonic()
        self._on_fire(detection)

    def _text_in(self, detection: DetectionArea, image: Image.Image, now: float) -> bool:
        """Whether there is text in the picture. Found text is acted on at once; when there is none, it is looked
        for again only after TEXT_RECHECK_SECONDS, not at every look."""
        key = id(detection)
        last = self._text_checked.get(key)
        if last is not None and not last[1] and now - last[0] < TEXT_RECHECK_SECONDS:
            return False
        found = self._text_present(detection, image)
        self._text_checked[key] = (now, found)
        return found

    def _text_present(self, detection: DetectionArea, image: Image.Image) -> bool:
        """Text in the picture, and (when a text color is set) text of that color. The color is looked at first: it is
        quick, and without it there is no need to read the picture."""
        if detection.text_color and not color_present(image, detection.text_color, detection.color_tolerance):
            return False
        return bool(self._has_text(image))

    def _safe_capture(self, detection: DetectionArea) -> Image.Image | None:
        if not detection.is_set:
            return None
        try:
            return self._capture(detection.region)
        except Exception:
            logging.getLogger(__name__).debug("Ignored an error (detection_service.py line 314)", exc_info=True)
            return None


def detections_from_previous_version(
    data: dict | None,
    layout_path: str,
    pictures_dirs: list[str],
) -> list[dict]:
    """A previous version's detection areas, as to_dict() dicts. Their
    pictures were saved as "<name>.png" in a "detection images/<layout
    name>" folder; pictures_dirs are the folders that may hold that."""
    layout_name = os.path.splitext(os.path.basename(layout_path))[0]
    detections = []
    for area in (data or {}).get("detection_areas", []):
        old_name = area.get("name") or f"Detection Area: {chr(65 + len(detections))}"
        detection = DetectionArea(
            name=previous_version_name(old_name),
            target=previous_version_name(area.get("target_read_area") or ""),
            match_percent=int(round(float(area.get("match_percent", MATCH_PERCENT_DEFAULT)))),
            wait_ms=int(area.get("read_after_ms", 0) or 0),
            only_if_text=bool(area.get("only_read_if_text", False)),
            text_color=_valid_color(area.get("text_color")),
            # Its tolerance was out of 255 (the colors' own scale); here it is a percentage, in steps of 5.
            color_tolerance=max(0, min(100, 5 * round(float(area.get("color_tolerance", 30) or 0) * 100 / 255 / 5))),
        )
        if detection.text_color:
            # The previous version looked at the text whenever a color was set, with the box for text off too.
            detection.only_if_text = True
        coords = area.get("image_area_coords")
        safe_name = old_name.replace(":", "_").replace("/", "_").replace("\\", "_")
        for folder in pictures_dirs:
            picture_path = os.path.join(folder, "detection images", layout_name, f"{safe_name}.png")
            if coords and len(coords) == 4 and os.path.exists(picture_path):
                try:
                    problem = ""
                    with Image.open(picture_path, formats=["PNG"]) as picture:
                        if picture.width * picture.height <= MAX_PICTURE_PIXELS:
                            detection.set_picture(tuple(int(v) for v in coords), picture)
                        else:
                            problem = f"it claims to be {picture.width} by {picture.height} pixels"
                except Image.DecompressionBombError:
                    problem = "it claims to be far too many pixels"
                except (OSError, ValueError):
                    problem = "it isn't a readable PNG picture"
                if problem:
                    detection.picture_problem = problem
                    detection.refused_file = picture_path
                break
        if detection.region is None and coords and len(coords) == 4:
            detection.region = tuple(int(v) for v in coords)
        entry = detection.to_dict()
        if detection.picture_problem:
            entry[REFUSED_KEY] = detection.picture_problem
            entry[REFUSED_FILE_KEY] = detection.refused_file
        detections.append(entry)
    return detections


def previous_version_name(name: str) -> str:
    """The previous version named these "Detection Area: A", "Area Combo: B"."""
    return name.replace("Detection Area: ", "Detection Area ", 1).replace("Area Combo: ", "Area Combo ", 1)
