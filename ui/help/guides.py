"""The start guides: what each step says, what it points at, and how it is noticed that it was done. The bubble itself is
ui/widgets/coach_marks.py. Nothing here presses a button or changes a tab for the person."""
from collections.abc import Callable

from PySide6.QtCore import QObject, QTimer

from services.automation import read_service
from services.translation import translation_service
from ui.read_areas.auto_read_area_row import AutoReadAreaRow
from ui.read_areas.image_processing_dialog import ImageProcessingDialog
from ui.read_areas.read_area_row import ReadAreaRow
from ui.widgets.coach_marks import CoachMarks, GuideStep, Spot

# The title and the line about it, for the Help & Info tab. A guide's number is its place here, counted from 1.
GUIDES = (
    ("How to read any text", "Make a layout and read any text you drag over."),
    ("How to read one spot again", "Draw a box once, then read it with one key."),
    ("Edit the voice dropdown", "Pick which voices you see, and how fast they read."),
    ("How to help with hard-to-read text", "Image Processing: make the text clearer before it is read."),
    ("How to change or skip words", "Text Rules: leave words out, or say something else."),
    ("How to read without pressing a key", "Automations: the app reads when the screen changes."),
    ("How to hear it in your language", "Translate the text before it is read."),
)
BASIC_GUIDES = 3  # The ones that are always shown; the rest are under More Guides.


QUIET_LOOKS = 4  # The voice has to be silent this many looks in a row before the next words are said.
LOOK_MS = 100
# What a voice should say where the words on screen are signs.
SPOKEN = (("\u2192", ""), ("\u2190", ""), ("\u25b2 and \u25bc", "the up and down arrows"), ("+ ", ""), ("...", ""))


class _Voice(QObject):
    """Says the words of the steps, when Read Guide Aloud is on. It never talks over an area being read: it waits for that to end, and
    words that a reading cut off are said again after it."""

    def __init__(self, window, parent: QObject) -> None:
        super().__init__(parent)
        self.window = window
        self.tts = window.tts_service
        self.words = ""
        self.waiting = False  # The words are still to be said.
        self.talking = False  # What is being heard is the guide's own words.
        self.quiet = 0
        self.timer = QTimer(self)
        self.timer.timeout.connect(self._look)
        self.timer.start(LOOK_MS)
        window.read_areas_page.scan_finished.connect(self._on_read)

    def say(self, words: str) -> None:
        for sign, spoken in SPOKEN:
            words = words.replace(sign, spoken)
        self.words = words
        self.waiting = True
        if self.talking:  # The last step's words are old now.
            self._hush()

    def stop(self) -> None:
        self.timer.stop()
        self.waiting = False
        if self.talking:
            self._hush()
        self.window.read_areas_page.scan_finished.disconnect(self._on_read)

    def _hush(self) -> None:
        self.talking = False
        try:
            read_service.stop_reading(self.tts)
        except RuntimeError:
            pass  # No speech engine on this system.

    def _on_read(self, *_args) -> None:
        if self.talking:
            self.talking = False
            self.waiting = True

    def _look(self) -> None:
        try:
            busy = self.tts.is_speaking() or self.tts.is_generating()
        except RuntimeError:
            return
        self.quiet = 0 if busy else self.quiet + 1
        if self.quiet < QUIET_LOOKS:
            return
        self.talking = False
        on, voice, speed = self.window.help_page.guide_voice()
        if self.waiting and on and voice:
            self.waiting = False
            self.talking = True
            self.quiet = 0
            read_service.speak_text(self.tts, self.words, voice, speed=speed)


def show_last_picture(window) -> CoachMarks:
    """Two steps from the help about a black picture: where the Debug Console is, and where the picture is in it."""
    def console():
        debug = window._debug_window
        return debug if debug is not None and debug.isVisible() else None

    def file_menu() -> Spot:
        bar = window.menuBar()
        return Spot(bar, bar.actionGeometry(bar.actions()[0]), side="right")

    seen = []  # The console, once it is up: the guide ends when it is closed.

    def opened() -> bool:
        debug = console()
        if debug is None or not debug.isActiveWindow():  # One left open behind the program is not seen yet.
            return False
        seen.append(debug)
        return True

    def picture() -> Spot | None:
        debug = console()
        if debug is None:
            return None
        if not debug._image_panel.isVisible():
            return Spot(debug._show_image_checkbox, words='Tick "Show Last Captured Image".')
        return Spot(debug._image_panel, side="right")  # Beside the window, so the picture is not covered.

    return CoachMarks(window, [
        GuideStep('Click "File", then "Debug Console".', file_menu, opened),
        GuideStep(
            'This is the last picture the app took. Read an area first if there is none. If it is black, turn on '
            '"Fullscreen Mode" in Settings. Close this window when done.', picture, lambda: bool(seen) and not seen[0].isVisible()),
    ])


class _Guide:
    """What the steps need to look at and to remember while a guide is up."""

    def __init__(self, window) -> None:
        self.window = window
        self.page = window.read_areas_page
        self.voices = window.voice_manager_page
        self.row = None  # The area the guide is about.
        self.was = None  # How something was when the step began.
        self.read = False  # The area was read since the step began.

    # -- pointing --------------------------------------------------------------------------------

    def on_tab(self, name: str) -> bool:
        from ui.main_window import TAB_NAMES

        return self.window.page_stack.currentIndex() == TAB_NAMES.index(name)

    def tab(self, name: str) -> Spot:
        from ui.main_window import BOTTOM_TAB_NAMES, MAIN_TAB_NAMES

        if name in MAIN_TAB_NAMES:
            tabs, row = self.window.main_tab_list, MAIN_TAB_NAMES.index(name)
        else:
            tabs, row = self.window.bottom_tab_list, BOTTOM_TAB_NAMES.index(name)
        return Spot(tabs.viewport(), tabs.visualItemRect(tabs.item(row)), side="right", words=f"Open the {name} tab.")

    def at(self, tab: str, spot: Callable[[], Spot | None]) -> Callable[[], Spot | None]:
        """A step on a tab: on another tab, it points at the tab to open first."""
        return lambda: spot() if self.on_tab(tab) else self.tab(tab)

    def open_tab(self, name: str) -> GuideStep:
        return GuideStep(f"Open the {name} tab.", lambda: self.tab(name), lambda: self.on_tab(name))

    # -- the areas -------------------------------------------------------------------------------

    def area(self):
        """The guide's area, or the first one there is. None when there is none."""
        if self.row not in self.page._rows:
            self.row = self.page._rows[0] if self.page._rows else None
        return self.row

    def area_part(self, part: str, words: str = "") -> Callable[[], Spot | None]:
        def spot() -> Spot | None:
            row = self.area()
            return Spot(getattr(row, part), words=words) if row is not None else None

        return self.at("Read Areas", spot)

    def new_area(self, kind: str, choice: str, words: str) -> GuideStep:
        """New Area..., and in its window the kind of area. Done when an area of that kind has been added."""
        def of_kind() -> list:
            return [row for row in self.page._rows if isinstance(row, kind_class) and row.ocr_engine != "selected_text"]

        kind_class = AutoReadAreaRow if choice == "quick" else ReadAreaRow

        def enter() -> None:
            self.was = set(of_kind())

        def done() -> bool:
            added = [row for row in of_kind() if row not in self.was]
            if not added or self.page._new_area_choices:
                return False
            self.row = added[-1]
            return True

        def spot() -> Spot | None:
            picking = self.page._new_area_choices
            if picking:
                return Spot(picking[choice], side="right")
            return Spot(self.page._new_area_button, words='Click "+ New Area...".')

        return GuideStep(words, self.at("Read Areas", spot), done, enter)

    def set_hotkey(self, words: str) -> GuideStep:
        def has_key() -> bool:
            return self.area() is not None and self.area().hotkey is not None

        return GuideStep(words, self.area_part("hotkey_button"), has_key, already=has_key)

    def watch_reading(self) -> None:
        self.read = False
        row = self.area()
        if row is not None:
            row.read_finished.connect(self._on_read)

    def _on_read(self, *_args) -> None:
        self.read = True

    def panel_spot(self, part: str) -> Callable[[], Spot | None]:
        """A control in the panel of the guide's area. While that panel is not up, the area in the list to click first."""
        def spot() -> Spot | None:
            row = self.area()
            if row is None:
                return None
            if self.page._active_row is not row:
                return Spot(row.name_edit, words="Click your area in the list.")
            return Spot(getattr(self.page, part))

        return self.at("Read Areas", spot)

    def have_area(self) -> GuideStep:
        """Skipped when there is an area already."""
        return GuideStep(
            'Add an area first: click "+ New Area...".', self.at("Read Areas", lambda: Spot(self.page._new_area_button)),
            lambda: bool(self.page._rows) and not self.page._new_area_choices)

    def hear(self, words: str) -> GuideStep:
        def spot() -> Spot | None:
            row = self.area()
            if row is None:
                return None
            return Spot(row.hotkey_button, words="" if row.hotkey else 'Click "Click to set hotkey", press a key, then press it.')

        return GuideStep(words, self.at("Read Areas", spot), lambda: self.read, self.watch_reading, button="Next")

    # -- common steps ----------------------------------------------------------------------------

    def save(self, words: str) -> GuideStep:
        def enter() -> None:
            self.was = self.window.saves

        def spot() -> Spot:
            bar = self.window.menuBar()
            return Spot(bar, bar.actionGeometry(bar.actions()[0]))

        return GuideStep(words, spot, lambda: self.window.saves > self.was, enter, button="Next")

    def end(self, number: int) -> GuideStep:
        extra = []
        if number < len(GUIDES):
            extra.append(("Next Guide", lambda: self.window.start_guide(number + 1)))
        words = f'That was "{GUIDES[number - 1][0]}".' if number < len(GUIDES) else "That was the last guide. Have fun!"
        return GuideStep(words, lambda: Spot(self.window.centralWidget(), side="inside"), button="Finish", extra=extra, last=True)

    # -- the guides ------------------------------------------------------------------------------

    def read_anything(self) -> list[GuideStep]:
        window = self.window
        settings = window.settings_page

        def new_layout_enter() -> None:
            self.was = window.layouts_made

        def overlay():
            row = self.area()
            return getattr(row, "_area_overlay", None)

        def picked() -> bool:
            row = self.area()
            return row is not None and row.region is not None and overlay() is None

        def drag_spot() -> Spot | None:
            if overlay() is not None:
                return Spot(overlay(), side="inside")
            row = self.area()
            return Spot(row.hotkey_button, words="Press your key again.") if row is not None else None

        def action_step(action, words: str) -> GuideStep:
            def has_key() -> bool:
                return action.hotkey is not None

            return GuideStep(words, self.at("Settings", lambda: Spot(action.button)), has_key, already=has_key)

        steps = [
            self.open_tab("My Layouts"),
            GuideStep(
                'Click "New Layout" and give it a name.',
                self.at("My Layouts", lambda: Spot(window.my_layouts_tab.my_layouts._new_button)),
                lambda: window.layouts_made > self.was, new_layout_enter),
            self.open_tab("Read Areas"),
            self.new_area("quick", "quick", 'Pick "Quick Read Area".'),
            self.set_hotkey('Click "Click to set hotkey" and press the key you want.'),
            GuideStep("Press your key.", self.area_part("hotkey_button"), lambda: overlay() is not None or picked()),
            GuideStep("Drag a box around any text you can find. It's read out loud.", drag_spot, picked),
        ]
        if settings.stop_hotkey is not None:
            steps += [
                self.open_tab("Settings"),
                action_step(settings.stop_hotkey, 'Set a "Stop Reading" key.'),
                action_step(settings.pause_hotkey, 'Set a "Pause / Resume" key.'),
                GuideStep("Read something again, then try both keys.", lambda: Spot(window.centralWidget(), side="inside"), button="Next"),
            ]
        return steps

    def same_spot(self) -> list[GuideStep]:
        page = self.page

        def editor():
            return page._read_areas_editor

        def in_editor() -> Spot | None:
            return Spot(editor(), side="inside") if editor() is not None else None

        def done_button() -> Spot | None:
            return Spot(editor()._done_button) if editor() is not None else None

        return [
            self.new_area("box", "box", 'Pick "Read Area".'),
            # Goes on with Next, not by itself when the box moves: the words about the corner are still being read then.
            GuideStep(
                "Drag the box over any text you can find, then pull a corner to make it fit.",
                in_editor, lambda: editor() is None, button="Next"),
            GuideStep('Click "Done".', done_button, lambda: editor() is None),
            self.set_hotkey('You\'re back in the program. Click "Click to set hotkey" and press a key.'),
            GuideStep(
                "Make sure the text in your box can be seen, then press your key.",
                self.area_part("hotkey_button"), lambda: self.read, self.watch_reading, button="Next"),
            self.save('Click "File", then "Save". Your layout keeps your areas.'),
        ]

    def hard_text(self) -> list[GuideStep]:
        # A Read Area with a box shows its text in the preview, so it is picked when there is one.
        self.row = next((row for row in self.page._rows if isinstance(row, ReadAreaRow)), None)

        def dialog():
            return next((each for each in self.page.findChildren(ImageProcessingDialog) if each.isVisible()), None)

        def in_dialog(part: str) -> Callable[[], Spot | None]:
            return lambda: Spot(getattr(dialog(), part), side="above") if dialog() is not None else None

        def picked() -> bool:
            return self.area() is not None and self.page._active_row is self.area()

        return [
            self.have_area(),
            GuideStep("Click your area in the list.", self.at("Read Areas", lambda: Spot(self.area().name_edit) if self.area() else None), picked),
            GuideStep(
                'Check "Enable Image Processing".', self.panel_spot("_preprocess_checkbox"),
                lambda: picked() and self.page._preprocess_checkbox.isChecked(),
                already=lambda: self.area() is not None and self.area().preprocess_enabled),
            GuideStep('Click "Image Processing...".', self.panel_spot("_image_processing_button"), lambda: dialog() is not None),
            GuideStep(
                'Move the sliders until the text looks clear, then click "Read Current Preview".', in_dialog("_read_button"),
                lambda: dialog() is None, button="Next"),
            GuideStep('Click "Apply".', in_dialog("_apply_button"), lambda: dialog() is None),
        ]

    def change_words(self) -> list[GuideStep]:
        filters, replacement = self.window.text_filters_page, self.window.text_replacement_page

        def note_rules() -> None:
            self.was = len(replacement.text_replacements.rules)

        def on_rules(part: Callable[[], Spot]) -> Callable[[], Spot | None]:
            return self.at("Text Rules", part)

        return [
            self.open_tab("Text Rules"),
            GuideStep(
                'Under "Ignored Words", type a word you don\'t want to hear.', on_rules(lambda: Spot(filters._ignored_words_edit)),
                button="Next"),
            GuideStep(
                'Next to "Add Rule", click "Text Replacement".', on_rules(lambda: Spot(replacement._add_button, side="above")),
                lambda: len(replacement.text_replacements.rules) > self.was, note_rules, button="Next"),
            GuideStep(
                "Double-click the new line, and type a word and what to say instead.",
                on_rules(lambda: Spot(replacement._table, side="above")), button="Next"),
        ]

    def read_by_itself(self) -> list[GuideStep]:
        page = self.window.automations_page
        detections = page.detections

        def note_areas() -> None:
            self.was = len(detections._widgets)

        def card():
            return detections._widgets[-1] if detections._widgets else None

        def on_card(part: str) -> Callable[[], Spot | None]:
            return self.at("Automations", lambda: Spot(getattr(card(), part)) if card() is not None else None)

        def note_trigger() -> None:
            self.was = card()._target_combo.currentIndex() if card() is not None else None

        return [
            self.open_tab("Automations"),
            GuideStep(
                'Click "+ Add Detection Area".', self.at("Automations", lambda: Spot(detections._add_button)),
                lambda: len(detections._widgets) > self.was, note_areas),
            GuideStep(
                'Click "Set Detection Area", and drag over something that shows up together with the text.', on_card("set_area_button"),
                lambda: card() is None or card().set_area_button.text() == "Change Detection Area"),
            GuideStep(
                'Next to "Trigger", pick your area.', on_card("_target_combo"),
                lambda: card() is None or card()._target_combo.currentIndex() != self.was, note_trigger, button="Next"),
            GuideStep(
                'Click "Start Monitoring All Areas".', self.at("Automations", lambda: Spot(detections._monitor_button)),
                lambda: detections.is_monitoring, button="Next", already=lambda: detections.is_monitoring),
        ]

    def your_language(self) -> list[GuideStep]:
        addons = self.window.addons_page

        def tabs_spot() -> Spot | None:
            # Not while the panel of an add-on is open over the page.
            return Spot(addons._tabs.tabBar()) if addons._content.isEnabled() else None

        return [
            self.open_tab("Add-ons"),
            GuideStep(
                "Pick a translator, then install and enable it.", self.at("Add-ons", tabs_spot),
                lambda: bool(translation_service.engine()) and addons._content.isEnabled(), button="Next",
                already=lambda: bool(translation_service.engine())),
            self.have_area(),
            GuideStep(
                'Check "Translate the text that is found in this area".', self.panel_spot("_detail_translate"),
                lambda: self.area() is not None and self.page._active_row is self.area() and self.page._detail_translate.isChecked(),
                already=lambda: self.area() is not None and self.area().translate),
            GuideStep('Pick your languages at "From" and "To".', self.panel_spot("_translate_to_combo"), button="Next"),
            self.hear("Press your key."),
        ]

    def choose_voices(self) -> list[GuideStep]:
        voices = self.voices

        def voice_step(words: str, part: str, done=None) -> GuideStep:
            def enter() -> None:
                self.was = voices._list.count()

            return GuideStep(
                words, self.at("Voice Manager", lambda: Spot(getattr(voices, part))),
                (lambda: done(voices._list.count())) if done else (lambda: False), enter, button="Next")

        def note_voice() -> None:
            row = self.area()
            self.was = row.voice_combo.currentIndex() if row is not None else None

        def voice_picked() -> bool:
            row = self.area()
            return row is not None and row.voice_combo.currentIndex() != self.was

        def hear_spot() -> Spot | None:
            row = self.area()
            if row is None:
                return None
            words = "" if row.hotkey else 'Click "Click to set hotkey", press a key, then press it to hear the voice.'
            return Spot(row.hotkey_button, words=words)

        return [
            self.open_tab("Voice Manager"),
            # Removing comes first: until it is changed, every installed voice is in My Voices, so there is nothing to add.
            voice_step('Click a voice in My Voices that you don\'t need, then "← Remove".', "_remove_button", lambda now: now < self.was),
            voice_step('Want it back? Click it on the left, then "Add →".', "_add_button", lambda now: now > self.was),
            voice_step("Use ▲ and ▼ to put your favorites on top.", "_move_up_button"),
            voice_step('Under "Format", choose what each voice shows.', "_format_button"),
            self.open_tab("Read Areas"),
            self.have_area(),
            GuideStep("Pick a voice for your area.", self.panel_spot("_detail_voice"), voice_picked, note_voice, button="Next"),
            GuideStep("Set the reading speed.", self.panel_spot("_detail_speed"), button="Next"),
            GuideStep("Press your key to hear it.", self.at("Read Areas", hear_spot), lambda: self.read, self.watch_reading, button="Next"),
            self.save('Click "File", then "Save".'),
        ]


def start(window, number: int) -> CoachMarks:
    """Starts guide `number` (from 1) on the main window."""
    guide = _Guide(window)
    build = (
        guide.read_anything, guide.same_spot, guide.choose_voices, guide.hard_text, guide.change_words, guide.read_by_itself,
        guide.your_language)[number - 1]
    marks = CoachMarks(window, [*build(), guide.end(number)])
    marks.guide = guide  # Kept as long as the bubble is.
    voice = _Voice(window, marks)
    marks.said.connect(voice.say)
    marks.finished.connect(voice.stop)
    return marks
