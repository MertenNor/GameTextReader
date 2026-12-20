"""Which OCR engine reads every area, and each engine's options (its language, and whether unsure text is
left out). No Qt/UI code here: the screens that show these choices call the methods below, and listen
for changes with subscribe_saved (something the user changed, to be saved) and subscribe_view (something
to show again, like the list of engines)."""
from collections.abc import Callable

from services.ocr import ocr_service, tesseract_service


def online_note_text(engine: str) -> str:
    """What using this engine means, in plain words: the picture is sent away, it's slower, and an AI
    model is paid by what it looks at."""
    if engine == "ollama_vision":
        return (
            "Each picture is sent to the Ollama program on this computer, and an AI model reads it. Nothing goes over "
            "the internet and it costs nothing, but it can take several seconds, longer on a weak computer."
        )
    if ocr_service.is_ai(engine):
        return (
            "This is an AI model. Each picture you read is sent over the internet to it, which can take a few seconds, "
            "and every picture uses part of your credit (tokens). Reading often, like Auto Read does, adds up fast. "
            "Set a spending limit on the service's website."
        )
    return (
        "Each picture you read is sent over the internet to be read, which is slower than reading on this computer, "
        "and counts against the service's free amount (the bar on its Add-ons tile shows how much)."
    )


# Saved as the OCR engine when the user turned the default one off and left none: reads then need an engine of their own.
NO_ENGINE = "none"


class OcrPreferences:
    def __init__(self) -> None:
        # The engine in use, and the one the user picked (which is kept while it's missing).
        self.engine: str | None = None
        self._choice: str | None = None
        # The user turned the default engine off and picked no other: no engine is in use until one is enabled.
        self._none = False
        self.languages: dict[str, str] = {}
        self.skip_unsure = False
        # Whether the one-time message about an online engine finding the language itself was shown.
        self.online_notice_seen = False
        self.min_confidence_value = ocr_service.MIN_CONFIDENCE_DEFAULT
        self._saved_listeners: list[Callable[[], None]] = []
        self._view_listeners: list[Callable[[], None]] = []
        # The names of the read areas that read with an engine of their own (engine id -> names). Set by
        # whoever knows the areas.
        self.areas_using: Callable[[str], list[str]] = lambda engine: []

    # -- listening ----------------------------------------------------------------------

    def subscribe_saved(self, listener: Callable[[], None]) -> None:
        """listener is called when the user changes something that should be saved."""
        self._saved_listeners.append(listener)

    def subscribe_view(self, listener: Callable[[], None]) -> None:
        """listener is called when what is shown should be shown again."""
        self._view_listeners.append(listener)

    def _saved(self) -> None:
        for listener in list(self._saved_listeners):
            listener()
        self.notify_view()

    def notify_view(self) -> None:
        for listener in list(self._view_listeners):
            try:
                listener()
            except RuntimeError:
                # Its widget is already gone.
                self._view_listeners.remove(listener)

    # -- the engines ----------------------------------------------------------------------

    def refresh_engines(self) -> None:
        """The engine in use, after engines came or went (RapidOCR joins Windows OCR once its add-on is
        installed, and leaves when it's removed; an online one once it is set up). The engine the user
        picked stays picked while it's missing, and comes back with it."""
        available = ocr_service.available_engines()
        if ocr_service.RAPID_OCR not in available:
            ocr_service.unload(ocr_service.RAPID_OCR)
        if self._none:
            self.engine = None
        elif self._choice in available:
            self.engine = self._choice
        else:
            self.engine = available[0] if available else None
        if self.engine is not None:
            ocr_service.prepare(self.engine, self.language())
        if tesseract_service.take_new_sighting():
            self._saved()  # Tesseract was found for the first time: remembered with the settings.
        self.notify_view()

    def mark_online_notice_seen(self) -> None:
        self.online_notice_seen = True
        self._saved()

    def choose_engine(self, engine: str) -> None:
        """Reads every area with this engine (an area can have one of its own)."""
        self._choice = engine
        self._none = False
        self.engine = engine
        ocr_service.prepare(engine, self.language())
        self._saved()

    def disable_engine(self) -> None:
        """Turns the engine in use off and leaves none: an area then reads only with an engine of its own (or
        reads text, not a picture), and any other read says there is no OCR engine."""
        self._none = True
        self._choice = None
        self.engine = None
        self._saved()

    def engine_for_area(self, area_engine: str) -> str | None:
        """The engine a read area reads with: its own if it has one that can be used now, else the one
        chosen for every area."""
        return area_engine if area_engine and area_engine in ocr_service.available_engines() else self.engine

    # -- language ---------------------------------------------------------------------------

    def language(self) -> str | None:
        """The chosen language for the engine in use, or None for its default."""
        return self.language_for(self.engine)

    def language_for(self, engine: str | None) -> str | None:
        """The chosen language for one engine (an area can read with another than the one in use), or
        None for its default."""
        return self.languages.get(engine) if engine else None

    def set_language(self, engine: str, language: str) -> None:
        self.languages[engine] = language
        if engine == self.engine:
            ocr_service.prepare(engine, language)
        self._saved()

    def forget_language(self, engine: str) -> None:
        """Back to the engine's default (its language pack was deleted)."""
        if self.languages.pop(engine, None) is not None:
            for listener in list(self._saved_listeners):
                listener()

    # -- Tesseract ----------------------------------------------------------------------------

    def tesseract_was_added(self) -> bool:
        """Whether Tesseract was set up before (found once, a file chosen, or picked as the OCR engine), so that
        when it is gone the app says its file is missing."""
        return tesseract_service.was_seen() or bool(tesseract_service.custom_path()) or self._choice == ocr_service.TESSERACT_OCR

    def forget_tesseract(self) -> None:
        """For a Tesseract whose file is gone (the user deleted it outside this app): it no longer counts as set up,
        so it leaves the installed add-ons. If it was the engine chosen for every area, that choice is dropped too and
        the next engine that works takes over. It comes back by itself if Tesseract is found again."""
        tesseract_service.set_seen(False)
        tesseract_service.set_custom_path("")
        if self._choice == ocr_service.TESSERACT_OCR:
            self._choice = None
        self.refresh_engines()
        self._saved()

    def set_tesseract_page_mode(self, mode: int) -> None:
        """How Tesseract reads a picture (a mode from tesseract_service.PAGE_MODES)."""
        tesseract_service.set_page_mode(mode)
        for listener in list(self._saved_listeners):
            listener()

    def set_tesseract_path(self, path: str) -> None:
        """The tesseract.exe the user chose ("" looks in the usual places again)."""
        tesseract_service.set_custom_path(path)
        self.refresh_engines()
        for listener in list(self._saved_listeners):
            listener()

    # -- unsure text ------------------------------------------------------------------------

    def min_confidence(self) -> int | None:
        """The confidence to require of the engine in use, or None when unsure text is kept (option off, or
        the engine can't tell)."""
        return self.min_confidence_for(self.engine)

    def min_confidence_for(self, engine: str | None) -> int | None:
        if self.skip_unsure and engine in ocr_service.ENGINES_WITH_CONFIDENCE:
            return self.min_confidence_value
        return None

    def set_skip_unsure(self, skip: bool) -> None:
        self.skip_unsure = skip
        self._saved()

    def set_min_confidence(self, value: int) -> None:
        self.min_confidence_value = value
        self._saved()

    # -- saved settings ---------------------------------------------------------------------

    def apply(self, settings) -> None:
        """Takes the saved settings (e.g. at startup), without reporting a change."""
        self.languages = dict(settings.ocr_languages)
        self.skip_unsure = settings.ocr_skip_unsure
        self.min_confidence_value = settings.ocr_min_confidence
        self._none = settings.ocr_engine == NO_ENGINE
        self._choice = None if self._none else settings.ocr_engine
        self.online_notice_seen = settings.online_ocr_notice_seen
        tesseract_service.set_custom_path(settings.tesseract_path)
        tesseract_service.set_seen(settings.tesseract_seen)
        tesseract_service.set_page_mode(settings.tesseract_page_mode)
        self.refresh_engines()

    def fill(self, settings) -> None:
        settings.ocr_engine = NO_ENGINE if self._none else (self._choice or self.engine)
        settings.online_ocr_notice_seen = self.online_notice_seen
        settings.tesseract_path = tesseract_service.custom_path()
        settings.tesseract_seen = tesseract_service.was_seen()
        settings.tesseract_page_mode = tesseract_service.page_mode()
        settings.ocr_languages = dict(self.languages)
        settings.ocr_skip_unsure = self.skip_unsure
        settings.ocr_min_confidence = self.min_confidence_value
