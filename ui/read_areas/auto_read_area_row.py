"""A row of the Read Areas list for a Quick Read Area: every press of its hotkey picks a new region and reads it."""
from PySide6.QtCore import QRect, QTimer
from PySide6.QtGui import QPixmap
from PySide6.QtWidgets import QWidget

from services.automation import selected_text_service
from services.hotkeys.hotkey_service import HotkeyService
from services.ocr.image_processing_service import process_image
from services.automation.text_filter_service import TextFilters
from services.automation.text_replacement_service import TextReplacements
from services.speech.tts_service import TtsService
from ui.read_areas.area_row_base import AreaRowBase
from ui.read_areas.area_selector_overlay import AreaSelectorOverlay
from ui.read_areas.screen_snapshot import pil_to_qpixmap, qpixmap_to_pil
from ui.settings.settings_page import SettingsPage

# How long Windows' own minimize animation takes to settle before it's safe to
# grab a "clean" screenshot that doesn't still show this app mid-animation.
MINIMIZE_SETTLE_MS = 200


class AutoReadAreaRow(AreaRowBase):
    """One Quick Read Area's controls: name, hotkey, voice, and a Settings
    button.

    The name is fixed once created (auto-numbered, no rename), and there is
    no separate "Set Area" button: every press of the hotkey opens the picker
    and reads whatever was just selected. The other area type (ReadAreaRow)
    keeps its region, which is set through the bulk "Edit Read Areas" editor.
    """

    # Its spot is picked at every read, so there is nothing to capture ahead of time.
    can_capture_ahead = False

    def __init__(
        self,
        name: str,
        hotkey_service: HotkeyService,
        tts_service: TtsService,
        settings_page: SettingsPage,
        parent: QWidget | None = None,
        text_replacements: TextReplacements | None = None,
        text_filters: TextFilters | None = None,
    ) -> None:
        super().__init__(name, hotkey_service, tts_service, settings_page, parent, text_replacements, text_filters)

        self.freeze_screen = False
        self.minimize_before_capture = False
        # Show the frozen screen with this area's image processing applied.
        self.process_freeze_screen = False
        self._area_overlay: AreaSelectorOverlay | None = None

        # Quick Read Area names are fixed (auto-numbered "Quick Read Area N"),
        # never user-editable: read-only rather than a plain label so it
        # stays keyboard-focusable and NVDA can still read/select the text.
        self.name_edit.setReadOnly(True)

    def _hotkey_accessible_description(self) -> str:
        # Every press re-opens the picker and reads whatever was just
        # selected - there's no "just re-read the same region" mode, so the
        # description doesn't branch on whether a region already exists, only
        # on hotkey state.
        if self.hotkey is None:
            return "Click the hotkey button to set a hotkey, then press that hotkey to select and read this area."
        if self.region is None:
            return "Press this hotkey to select and read this area."
        return f"Current area: {self.region.width()} by {self.region.height()} pixels. Press this hotkey to reselect and read this area."

    def _perform_hotkey_action(self) -> None:
        # Always re-opens the picker, every press, regardless of whether a
        # region already exists. _on_area_selected reads immediately once the
        # new selection completes. An area that reads the selected text has no picture to pick.
        if self.read_clipboard:
            self.read_clipboard_text()
            return
        if self.ocr_engine == selected_text_service.SELECTED_TEXT:
            self.read_selected_text()
            return
        if not self._ocr_engine_ready():
            return  # No OCR engine: told, before a picker opens for nothing.
        self._start_area_selection()

    def _start_area_selection(self) -> None:
        if self.hotkey_service.is_suspended():
            # An overlay (this row's or another area's) is already open -
            # hotkeys are suspended for its whole lifetime, so treat that as
            # "a picker is already active" and refuse to open a second one,
            # whether this call came from this row's hotkey or another row's.
            self._finish_read()
            return

        main_window = self.hotkey_button.window()
        # Otherwise a game's own hotkeys (or another area's) held down while
        # dragging out a region could fire mid-selection.
        self.hotkey_service.suspend_all()

        overlay = AreaSelectorOverlay(self.name_edit.text())
        self._area_overlay = overlay
        if self.process_freeze_screen and self.preprocess_enabled:
            overlay.frozen_display_filter = self._processed_for_display
        overlay.area_selected.connect(lambda rect: self._on_area_selected(rect, main_window, overlay))
        overlay.cancelled.connect(lambda: self._on_area_selection_cancelled(main_window))

        if not self.minimize_before_capture:
            # Nothing to wait for: show right away, frozen or not, on top of
            # whatever's currently on screen (main window included).
            if self.freeze_screen:
                overlay.set_frozen(True)
            overlay.show()
            overlay.force_activate()
            return

        if main_window.isVisible():  # Not while it is in the tray.
            main_window.showMinimized()

        if self.freeze_screen:
            # Capture only after the minimize animation settles, so the
            # frozen snapshot doesn't just show our own window mid-animation
            # - and only show the overlay once it's already frozen, so
            # there's no visible "live, then frozen" flash.
            QTimer.singleShot(MINIMIZE_SETTLE_MS, lambda: self._show_frozen_overlay(overlay))
        else:
            # No snapshot to wait for, so show immediately: the overlay is
            # already topmost and covers the whole screen, so the minimize
            # animation plays hidden behind it instead of the user waiting
            # through it before anything visibly responds to the hotkey/click.
            overlay.show()
            overlay.force_activate()

    def _show_frozen_overlay(self, overlay: AreaSelectorOverlay) -> None:
        overlay.set_frozen(True)
        overlay.show()
        overlay.force_activate()

    def _processed_for_display(self, snapshot: QPixmap) -> QPixmap:
        processed = pil_to_qpixmap(process_image(qpixmap_to_pil(snapshot), self.processing_settings))
        # Processing can enlarge small images; the overlay needs it at the
        # snapshot's own size to line up with the screen.
        processed = processed.scaled(snapshot.size())
        processed.setDevicePixelRatio(snapshot.devicePixelRatio())
        return processed

    def _on_area_selected(self, rect: QRect, main_window: QWidget, overlay: AreaSelectorOverlay) -> None:
        # With Freeze Screen, what's read is the frozen picture the area was
        # picked on, not the live screen (which may have moved on by now).
        frozen_image = overlay.frozen_image(rect)
        self.region = rect
        self.update_accessible_names(self.name_edit.text())
        self.hotkey_service.resume_all()
        if main_window.isVisible():
            main_window.showNormal()
        self._area_overlay = None

        # Choosing the region and reading it are one continuous action, not
        # two separate hotkey presses.
        if self.minimize_before_capture:
            # Give the main window's restore animation time to settle first,
            # same reasoning as the freeze-screen capture elsewhere in this
            # file - otherwise a region overlapping where it reappears could
            # capture our own window mid-animation.
            QTimer.singleShot(MINIMIZE_SETTLE_MS, lambda: self._read(frozen_image))
        else:
            self._read(frozen_image)

    def _on_area_selection_cancelled(self, main_window: QWidget) -> None:
        self.hotkey_service.resume_all()
        if main_window.isVisible():
            main_window.showNormal()
        self._area_overlay = None
        self._finish_read()  # Nothing to read, so an automation can move on.
