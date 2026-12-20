"""The online translators other than Google's: DeepL and Microsoft Translator. They need a key from
the service (Microsoft's also a region), kept apart from the app's settings and layouts in
services/system/secret_store.py, and the text they translate is sent to them. No Qt/UI code here: callers
hand translate a text and the languages, and get the text back, or a TranslationError that says why not.

The key of Google Translate is kept here too, so every online service is looked after the same way.
"""
import logging
import json
import urllib.error
import urllib.request

from services.system import secret_store, web
from services.translation import online_languages
from services.translation.translation_error import TranslationError

GOOGLE, DEEPL, MICROSOFT = "google", "deepl", "microsoft"
# The AI services: OpenAI (translating and voices), Gemini, Claude, Ollama (a program on this computer:
# its "key" is the name of the model to use), Azure Speech (voices; a different Azure resource from
# Translator, so a key and region of its own) and ElevenLabs (voices).
OPENAI, GEMINI, CLAUDE, OLLAMA = "openai", "gemini", "claude", "ollama"
AZURE_SPEECH, ELEVENLABS = "azure_speech", "elevenlabs"
# For reading pictures (see online_ocr): Azure's Vision resource (a key and the address of the resource),
# OCR.space, and the vision model Ollama uses, which is a different model from the one it translates with.
AZURE_VISION, OCR_SPACE, OLLAMA_VISION = "azure_vision", "ocr_space", "ollama_vision"
# What each service's key (and a region, or a second thing) is kept as in the secret store.
KEY_NAMES = {
    GOOGLE: "google_translate_key",
    DEEPL: "deepl_key",
    MICROSOFT: "microsoft_translator_key",
    OPENAI: "openai_key",
    GEMINI: "gemini_key",
    CLAUDE: "claude_key",
    OLLAMA: "ollama_model",
    AZURE_SPEECH: "azure_speech_key",
    ELEVENLABS: "elevenlabs_key",
    AZURE_VISION: "azure_vision_key",
    OCR_SPACE: "ocr_space_key",
    OLLAMA_VISION: "ollama_vision_model",
}
EXTRA_NAMES = {
    MICROSOFT: "microsoft_translator_region",
    AZURE_SPEECH: "azure_speech_region",
    AZURE_VISION: "azure_vision_endpoint",
}

_DEEPL_FREE = "https://api-free.deepl.com/v2/"
_DEEPL_PAID = "https://api.deepl.com/v2/"
_MICROSOFT = "https://api.cognitive.microsofttranslator.com/translate"
# Each request carries this many pieces and characters at most, well under what the services take.
_MAX_PIECES = 50
_MAX_CHARACTERS = 4000
_TIMEOUT_SECONDS = 20


# -- the key -----------------------------------------------------------------------------------


def key(service: str) -> str | None:
    """The service's key, or None when none is set up (or Windows' secure storage can't be read)."""
    try:
        return secret_store.get(KEY_NAMES[service]) or None
    except OSError:
        logging.getLogger(__name__).debug("Ignored an error (online_translators.py line 62)", exc_info=True)
        return None


def set_key(service: str, value: str) -> None:
    secret_store.set(KEY_NAMES[service], value.strip())


def remove_key(service: str) -> None:
    secret_store.delete(KEY_NAMES[service])
    if service in EXTRA_NAMES:
        secret_store.delete(EXTRA_NAMES[service])


def extra(service: str) -> str:
    """Microsoft's region ("" when it has none, or for a service with no such thing)."""
    if service not in EXTRA_NAMES:
        return ""
    try:
        return secret_store.get(EXTRA_NAMES[service]) or ""
    except OSError:
        return ""


def set_extra(service: str, value: str) -> None:
    secret_store.set(EXTRA_NAMES[service], value.strip())


# -- asking the service ------------------------------------------------------------------------


def _post(url: str, headers: dict, payload, what: str, describe) -> object:
    """Sends the JSON payload and gives back the JSON answer. describe(error) says in words why an
    answer with an error code was refused."""
    request = urllib.request.Request(
        url,
        data=json.dumps(payload).encode("utf-8"),
        headers={"Content-Type": "application/json", "User-Agent": web.USER_AGENT, **headers},
    )
    try:
        with web.urlopen(request, timeout=_TIMEOUT_SECONDS) as response:
            return json.load(response)
    except urllib.error.HTTPError as error:
        raise TranslationError(describe(error)) from error
    except (urllib.error.URLError, TimeoutError) as error:
        raise TranslationError(f"Couldn't reach {what}{web.explain(error)}. Check your internet connection.") from error
    except ValueError as error:
        raise TranslationError(f"{what}'s answer wasn't what was expected.") from error


def _get(url: str, headers: dict, what: str, describe) -> object:
    request = urllib.request.Request(url, headers={"User-Agent": web.USER_AGENT, **headers})
    try:
        with web.urlopen(request, timeout=_TIMEOUT_SECONDS) as response:
            return json.load(response)
    except urllib.error.HTTPError as error:
        raise TranslationError(describe(error)) from error
    except (urllib.error.URLError, TimeoutError, ValueError) as error:
        raise TranslationError(f"Couldn't reach {what}{web.explain(error) if not isinstance(error, ValueError) else ''}.") from error


def _batches(pieces: list[str]):
    batch: list[str] = []
    size = 0
    for piece in pieces:
        if batch and (len(batch) >= _MAX_PIECES or size + len(piece) > _MAX_CHARACTERS):
            yield batch
            batch, size = [], 0
        batch.append(piece)
        size += len(piece)
    if batch:
        yield batch


def _message_of(error: urllib.error.HTTPError) -> str:
    try:
        data = json.load(error)
    except (ValueError, OSError):
        return ""
    if isinstance(data, dict):
        inner = data.get("error")
        if isinstance(inner, dict):
            return str(inner.get("message", ""))
        return str(data.get("message", ""))
    return ""


# -- DeepL --------------------------------------------------------------------------------------


def _deepl_base(api_key: str) -> str:
    # A free key says so at its end; it goes to the free service.
    return _DEEPL_FREE if api_key.endswith(":fx") else _DEEPL_PAID


def _deepl_error(error: urllib.error.HTTPError) -> str:
    if error.code == 403:
        return "DeepL says the key isn't valid. Check that all of it was copied (a free key ends with :fx)."
    if error.code == 456:
        return "DeepL says the free amount for this month is used up. It works again next month, or on a paid plan."
    if error.code == 429:
        return "DeepL says there were too many requests. Try again in a moment."
    message = _message_of(error)
    return f"DeepL: {message or f'error {error.code}'}"


def _deepl_request(api_key: str, pieces: list[str], source: str, target: str) -> list[str]:
    headers = {"Authorization": f"DeepL-Auth-Key {api_key}"}
    payload = {
        "text": pieces,
        "source_lang": online_languages.deepl_source(source),
        "target_lang": online_languages.deepl_target(target),
    }
    answer = _post(_deepl_base(api_key) + "translate", headers, payload, "DeepL", _deepl_error)
    try:
        texts = [str(item["text"]) for item in answer["translations"]]
    except (KeyError, TypeError) as error:
        raise TranslationError("DeepL's answer wasn't what was expected.") from error
    return texts


def deepl_test(api_key: str) -> str:
    """Slow. Translates a word with the key and asks how much of the month's free amount is used:
    a sentence saying so. Raises TranslationError."""
    api_key = api_key.strip()
    hello = _deepl_request(api_key, ["Hello"], "en", "fr")[0]
    sentence = f'DeepL translated "Hello" to "{hello}".'
    try:
        usage = _get(_deepl_base(api_key) + "usage", {"Authorization": f"DeepL-Auth-Key {api_key}"}, "DeepL", _deepl_error)
        used, limit = int(usage["character_count"]), int(usage["character_limit"])
        sentence += f" DeepL says {used:,} of {limit:,} characters are used this month." if limit else ""
    except (TranslationError, KeyError, TypeError, ValueError):
        logging.getLogger(__name__).debug("Ignored an error (online_translators.py line 195)", exc_info=True)
        pass
    return sentence


# -- Microsoft Translator --------------------------------------------------------------------


def _microsoft_error(error: urllib.error.HTTPError) -> str:
    if error.code == 401:
        return "Microsoft says the key isn't valid, or its region is wrong. Check both."
    if error.code == 403:
        return "Microsoft refused the key. The free amount for this month may be used up, or the key can't use Translator."
    if error.code == 429:
        return "Microsoft says there were too many requests. Try again in a moment."
    message = _message_of(error)
    return f"Microsoft Translator: {message or f'error {error.code}'}"


def _microsoft_request(api_key: str, region: str, pieces: list[str], source: str, target: str) -> list[str]:
    headers = {"Ocp-Apim-Subscription-Key": api_key}
    if region:
        headers["Ocp-Apim-Subscription-Region"] = region
    query = f"?api-version=3.0&from={online_languages.microsoft_code(source)}&to={online_languages.microsoft_code(target)}"
    answer = _post(_MICROSOFT + query, headers, [{"Text": piece} for piece in pieces], "Microsoft Translator", _microsoft_error)
    try:
        texts = [str(item["translations"][0]["text"]) for item in answer]
    except (KeyError, IndexError, TypeError) as error:
        raise TranslationError("Microsoft Translator's answer wasn't what was expected.") from error
    return texts


def microsoft_test(api_key: str, region: str) -> str:
    """Slow. Translates a word with the key: a sentence saying so. Raises TranslationError."""
    hello = _microsoft_request(api_key.strip(), region.strip(), ["Hello"], "en", "fr")[0]
    return f'Microsoft translated "Hello" to "{hello}".'


# -- translating ------------------------------------------------------------------------------


def translate(service: str, pieces: list[str], source: str, target: str) -> list[str]:
    """The pieces in the other language, in the same order. service is DEEPL or MICROSOFT."""
    api_key = key(service)
    if api_key is None:
        name = {DEEPL: "DeepL", MICROSOFT: "Microsoft Translator"}.get(service, service)
        raise TranslationError(f"{name} has no key set up.")
    answers: list[str] = []
    for batch in _batches(pieces):
        if service == DEEPL:
            answers += _deepl_request(api_key, batch, source, target)
        else:
            answers += _microsoft_request(api_key, extra(MICROSOFT), batch, source, target)
    return answers
