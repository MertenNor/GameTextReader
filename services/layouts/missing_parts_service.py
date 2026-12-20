"""What a layout needs that is not on this computer, and getting it: the add-ons (OCR engines, voice engines, translators) and the
downloadable voices (Piper and Kokoro) its areas use. No Qt/UI code here: callers ask for a plan, show it, and then hand it back to
be fetched. Windows voices can't be downloaded, and online voices need the person's own key, so those are only said, with the reason."""
from collections.abc import Callable
from dataclasses import dataclass, field

from services.addons import addon_service
from services.layouts import layout_catalog_service
from services.speech import kokoro_service, piper_service
from services.speech.voice_library_service import voice_library

KOKORO = "kokoro"


@dataclass
class Plan:
    """addons: (id, name) of add-ons to install. voices: (label, engine, key) of voices to download. cannot: (what, why) for what
    can't be fetched here."""
    addons: list[tuple[str, str]] = field(default_factory=list)
    voices: list[tuple[str, str, str]] = field(default_factory=list)
    cannot: list[tuple[str, str]] = field(default_factory=list)

    @property
    def can_fetch(self) -> bool:
        return bool(self.addons or self.voices)

    @property
    def anything(self) -> bool:
        return self.can_fetch or bool(self.cannot)

    def size(self) -> int:
        """About how many bytes fetching it all takes."""
        total = sum(addon_service.source(addon_id).approx_size for addon_id, _name in self.addons)
        for _label, engine, key in self.voices:
            voices = piper_service.catalog() if engine == "piper" else kokoro_service.catalog()
            total += next((voice.size for voice in voices if voice.key == key), 0)
        return total


def plan_for(addons: list[tuple[str, str]], voice_labels: list[str], system_voices: list[str]) -> Plan:
    """What is missing for a layout that names these add-ons ((id, name) pairs) and these voices (as the areas name them)."""
    plan = Plan()
    installable = {source.id for source in addon_service.sources()}
    for key, name in addons:
        if key in installable and layout_catalog_service.addon_here(key) is False:
            plan.addons.append((key, name))
    piper_by_label, kokoro_by_label = {}, {}
    for label in dict.fromkeys(voice_labels):
        if not label or layout_catalog_service.voice_here(label, system_voices):
            continue
        if label.startswith(piper_service.VOICE_PREFIX):
            if not piper_by_label:
                try:
                    piper_by_label = {piper_service.label_for_key(voice.key): voice.key for voice in piper_service.catalog()}
                except OSError:
                    plan.cannot.append((label, "The list of Piper voices could not be read. Check your internet connection."))
                    continue
            key = piper_by_label.get(label)
            if key:
                plan.voices.append((label, "piper", key))
            else:
                plan.cannot.append((label, "This Piper voice is not in the list of voices any more."))
        elif label.startswith(kokoro_service.VOICE_PREFIX):
            if not kokoro_by_label:
                kokoro_by_label = {kokoro_service.label_for_key(voice.key): voice.key for voice in kokoro_service.catalog()}
            key = kokoro_by_label.get(label)
            if not key:
                plan.cannot.append((label, "This Kokoro voice is not in the list of voices any more."))
                continue
            if layout_catalog_service.addon_here(KOKORO) is False and not any(item[0] == KOKORO for item in plan.addons):
                plan.addons.append((KOKORO, addon_service.source(KOKORO).name))  # The voice needs it first.
            plan.voices.append((label, "kokoro", key))
        elif label.startswith("["):
            plan.cannot.append((label, "This is an online voice. It needs your own key, which you set up in Add-ons."))
        else:
            plan.cannot.append((label, "This is a Windows voice. It can't be downloaded here: add it in Windows settings."))
    return plan


def fetch(plan: Plan, on_progress: Callable[[float, str], None], is_cancelled: Callable[[], bool]) -> list[str]:
    """Installs the add-ons, then downloads the voices, one after the other. on_progress gets (0.0-1.0 of everything, what is being
    fetched now). Gives a line for each part that failed (the rest is still fetched); raises addon_service.Cancelled when cancelled."""
    steps = [("addon", item) for item in plan.addons] + [("voice", item) for item in plan.voices]
    problems = []
    for number, (kind, item) in enumerate(steps):
        if is_cancelled():
            raise addon_service.Cancelled
        name = item[1] if kind == "addon" else item[0]

        def report(fraction: float, number=number, name=name) -> None:
            on_progress((number + fraction) / len(steps), name)

        report(0.0)
        try:
            if kind == "addon":
                source = addon_service.source(item[0])
                addon_service.install(source, addon_service.releases(source)[0], report, is_cancelled)
            else:
                _label, engine, key = item
                service = piper_service if engine == "piper" else kokoro_service
                voice = next(voice for voice in service.catalog() if voice.key == key)
                service.install_voice(voice, report, is_cancelled)
        except addon_service.Cancelled:
            raise
        except (OSError, ValueError, StopIteration, IndexError) as error:
            problems.append(f"{name}: {error}")
    # A voice that came is put in My Voices, so the dropdowns offer it and the layout's areas find it.
    got = [label for label, _engine, _key in plan.voices if label in voice_library.available([])]
    if got and voice_library.my_voices is not None:
        voice_library.set_my_voices(voice_library.my_voices + [label for label in got if label not in voice_library.my_voices])
    on_progress(1.0, "")
    return problems
