"""Grabs the pixels of a screen region. No Qt/UI code here: callers hand this
service a region in desktop coordinates and get back a plain PIL image.

Pillow's ImageGrab isolates most of the actual Windows/macOS/Linux(X11)
differences internally, but Windows needs one extra flag (see below) to
actually span every monitor - handled here so callers never need to know or
care which OS they're running on.
"""
import ctypes
import logging
import os
import sys
import time

from PIL import Image, ImageGrab

if sys.platform == "win32":
    import win32gui
    import win32process
    import win32ui

# Asks the window to draw everything, including DirectX/hardware-drawn
# content that a plain screen grab of a fullscreen game misses (black).
PW_RENDERFULLCONTENT = 0x00000002
# BitBlt's plain copy.
SRCCOPY = 0x00CC0020


def capture_region(bbox: tuple[int, int, int, int], fullscreen_mode: bool = False) -> Image.Image:
    """Capture the current screen pixels within bbox = (left, top, right, bottom),
    in desktop/global coordinates. Works across every monitor, not just the
    primary one.

    fullscreen_mode: capture straight from the window in front (usually the
    game) instead of the screen, for fullscreen games whose screen capture
    comes out black. Windows only; anywhere else, or if that window can't
    be captured, a normal screen capture is used instead."""
    started = time.perf_counter()
    image = _capture(bbox, fullscreen_mode)
    logging.debug(
        f"Captured {image.width} by {image.height} pixels at {bbox[0]},{bbox[1]} in "
        f"{round((time.perf_counter() - started) * 1000)} ms"
        f"{' (fullscreen mode)' if fullscreen_mode else ''}"
    )
    return image


def _capture(bbox: tuple[int, int, int, int], fullscreen_mode: bool) -> Image.Image:
    if fullscreen_mode and sys.platform == "win32":
        image = _capture_foreground_window(bbox)
        if image is not None:
            return image
        logging.info("Fullscreen mode couldn't capture the window in front, so the screen was captured instead")
    if sys.platform == "win32":
        # Without all_screens=True, Pillow on Windows only grabs the primary
        # monitor's device context and then crops bbox relative to that, so
        # a bbox on any other monitor (negative x, or x past the primary
        # monitor's width) silently produces a blank/wrong crop instead of
        # an error - this app's capture areas can be on any monitor.
        # But all_screens=True copies every monitor's whole picture just to crop a small part of it, which takes
        # tens of milliseconds and is done many times a second while detection areas are watched. Copying only the
        # rectangle is far cheaper; the whole-desktop grab stays as the fallback.
        try:
            return _capture_rectangle_windows(bbox)
        except Exception:  # noqa: BLE001 - any trouble with the fast way falls back to the sure one
            logging.getLogger(__name__).debug("The rectangle capture failed, using the whole-desktop one", exc_info=True)
        return ImageGrab.grab(bbox=bbox, all_screens=True)
    return ImageGrab.grab(bbox=bbox)


def _capture_rectangle_windows(bbox: tuple[int, int, int, int]) -> Image.Image:
    """Only the pixels of bbox, copied straight from the desktop (all monitors share its coordinates)."""
    left, top, right, bottom = bbox
    width, height = right - left, bottom - top
    if width <= 0 or height <= 0:
        raise ValueError("The region is empty")
    desktop_dc = win32gui.GetDC(0)
    source_dc = win32ui.CreateDCFromHandle(desktop_dc)
    memory_dc = source_dc.CreateCompatibleDC()
    bitmap = win32ui.CreateBitmap()
    try:
        bitmap.CreateCompatibleBitmap(source_dc, width, height)
        memory_dc.SelectObject(bitmap)
        memory_dc.BitBlt((0, 0), (width, height), source_dc, (left, top), SRCCOPY)
        return Image.frombuffer("RGB", (width, height), bitmap.GetBitmapBits(True), "raw", "BGRX", 0, 1)
    finally:
        win32gui.DeleteObject(bitmap.GetHandle())
        memory_dc.DeleteDC()
        source_dc.DeleteDC()
        win32gui.ReleaseDC(0, desktop_dc)


def _capture_foreground_window(bbox: tuple[int, int, int, int]) -> Image.Image | None:
    """bbox cropped out of the foreground window's own drawing, or None
    when that isn't possible (it's this app's own window, bbox isn't inside
    it, or the window refuses to draw)."""
    hwnd = win32gui.GetForegroundWindow()
    if not hwnd:
        return None
    _, pid = win32process.GetWindowThreadProcessId(hwnd)
    if pid == os.getpid():
        return None  # This app's own window: nothing to gain over a normal capture.

    left, top, right, bottom = win32gui.GetWindowRect(hwnd)
    width, height = right - left, bottom - top
    if width <= 0 or height <= 0:
        return None
    if bbox[0] < left or bbox[1] < top or bbox[2] > right or bbox[3] > bottom:
        return None

    window_dc = win32gui.GetWindowDC(hwnd)
    source_dc = win32ui.CreateDCFromHandle(window_dc)
    memory_dc = source_dc.CreateCompatibleDC()
    bitmap = win32ui.CreateBitmap()
    try:
        bitmap.CreateCompatibleBitmap(source_dc, width, height)
        memory_dc.SelectObject(bitmap)
        if not ctypes.windll.user32.PrintWindow(hwnd, memory_dc.GetSafeHdc(), PW_RENDERFULLCONTENT):
            return None
        window_image = Image.frombuffer("RGB", (width, height), bitmap.GetBitmapBits(True), "raw", "BGRX", 0, 1)
    finally:
        win32gui.DeleteObject(bitmap.GetHandle())
        memory_dc.DeleteDC()
        source_dc.DeleteDC()
        win32gui.ReleaseDC(hwnd, window_dc)

    return window_image.crop((bbox[0] - left, bbox[1] - top, bbox[2] - left, bbox[3] - top))
