"""The OCR engines that read a picture by sending it to another computer: Google Cloud Vision, Azure
AI Vision, OCR.space, and AI models that can look at a picture (OpenAI, Gemini, Claude, and a vision
model run by Ollama on this computer). Each needs the user's own key, kept apart from the app's settings
in services/system/secret_store.py, and each must be enabled first, so a picture is never sent anywhere by
accident. No Qt/UI code here: callers hand recognize() a PIL image and an engine id, and get the text
back, or a RuntimeError that says why not.

Reading a picture this way is slower than reading it on this computer (a second or several), and an AI
model is paid by what it looks at: every picture uses part of the user's credit.
"""
import base64
import io
import json
import logging
import os
import urllib.error
import urllib.parse
import urllib.request
import uuid

from PIL import Image

from constants import ONLINE_SERVICES_DIR
from services.system import web
from services.translation import ai_translators, google_languages
from services.translation import online_translators as keys

log = logging.getLogger(__name__)

GOOGLE_VISION = "google_vision"
AZURE_VISION = "azure_vision"
OCR_SPACE = "ocr_space"
OPENAI_VISION = "openai_vision"
GEMINI_VISION = "gemini_vision"
CLAUDE_VISION = "claude_vision"
OLLAMA_VISION = "ollama_vision"
ENGINES = (GOOGLE_VISION, AZURE_VISION, OCR_SPACE, OPENAI_VISION, GEMINI_VISION, CLAUDE_VISION, OLLAMA_VISION)
# The engines that are AI models, which take part of the user's credit for every picture.
AI_ENGINES = (OPENAI_VISION, GEMINI_VISION, CLAUDE_VISION, OLLAMA_VISION)
LABELS = {
    GOOGLE_VISION: "Google Vision (Online)",
    AZURE_VISION: "Azure Vision (Online)",
    OCR_SPACE: "OCR.space (Online)",
    OPENAI_VISION: "OpenAI AI Vision (Online)",
    GEMINI_VISION: "Gemini AI Vision (Online)",
    CLAUDE_VISION: "Claude AI Vision (Online)",
    OLLAMA_VISION: "Ollama AI Vision (On this computer)",
}
# Which key each uses (see online_translators): the key of the service's other features where it has them.
SERVICE_OF = {
    GOOGLE_VISION: keys.GOOGLE,
    AZURE_VISION: keys.AZURE_VISION,
    OCR_SPACE: keys.OCR_SPACE,
    OPENAI_VISION: keys.OPENAI,
    GEMINI_VISION: keys.GEMINI,
    CLAUDE_VISION: keys.CLAUDE,
    OLLAMA_VISION: keys.OLLAMA_VISION,
}
_STATE_FILE = os.path.join(ONLINE_SERVICES_DIR, "online_ocr.json")
_TIMEOUT_SECONDS = 60
# A picture bigger than this (the longest side, in pixels) is shrunk before it is sent: the services
# shrink it anyway, and a smaller picture is quicker to send and, for an AI model, cheaper.
_MAX_SIDE = 2000
# OCR.space's free keys take pictures up to this size (in bytes).
_OCR_SPACE_LIMIT = 1_000_000
_PROMPT = (
    "Read all the text in this picture, exactly as it is written, in reading order, with line breaks where "
    "the lines break. Keep it in the language it is written in: never translate it. Answer with only that "
    "text: no notes, no quotes, no description. If there is no text in the picture, answer with nothing at all."
)
# What an AI model answers when it was told to answer nothing but wants to say there is none.
_NO_TEXT_ANSWERS = {"no text", "no text found", "none", "n/a", "there is no text", "there is no text in the picture"}
# OCR.space names its languages with three letters; these are the ones its engine takes (this app's code: its code).
_OCR_SPACE_CODES = {
    "ar": "ara", "bg": "bul", "zh": "chs", "zt": "cht", "hr": "hrv", "cs": "cze", "da": "dan", "nl": "dut",
    "en": "eng", "fi": "fin", "fr": "fre", "de": "ger", "el": "gre", "hu": "hun", "it": "ita", "ja": "jpn",
    "ko": "kor", "pl": "pol", "pt": "por", "ru": "rus", "sl": "slv", "es": "spa", "sv": "swe", "th": "tha",
    "tr": "tur", "uk": "ukr", "vi": "vnm",
}
# Google Vision's hint for the two Chinese writings (the rest are the codes the other Google services use).
_GOOGLE_VISION_CODES = {"zh": "zh", "zt": "zh-Hant"}
# Azure's address must be one of Microsoft's, so the key can't be sent anywhere else by a typing mistake.
_AZURE_HOSTS = (".cognitiveservices.azure.com", ".api.cognitive.microsoft.com")


# -- the language ----------------------------------------------------------------------------------


def languages(engine: str) -> list[tuple[str, str]]:
    """The languages a picture can be said to be in for this engine, as (this app's code, name) pairs. Empty
    when the engine finds the language by itself and takes no hint (Azure Vision), so there is nothing to pick."""
    if engine == AZURE_VISION:
        return []
    names = [(code, name) for code, name, _ in google_languages.LANGUAGES]
    if engine == OCR_SPACE:
        return [(code, name) for code, name in names if code in _OCR_SPACE_CODES]
    return names


def _name_of(language: str | None) -> str:
    return next((name for code, name, _ in google_languages.LANGUAGES if code == language), "")


# -- enabled or disabled ----------------------------------------------------------------------------


def _enabled_list() -> list[str]:
    try:
        with open(_STATE_FILE, encoding="utf-8") as handle:
            data = json.load(handle)
    except (OSError, ValueError):
        return []
    return [str(item) for item in data.get("enabled", [])] if isinstance(data, dict) else []


def _write_enabled(enabled: list[str]) -> None:
    os.makedirs(os.path.dirname(_STATE_FILE), exist_ok=True)
    with open(_STATE_FILE, "w", encoding="utf-8") as handle:
        json.dump({"enabled": enabled}, handle)


def is_installed(engine: str) -> bool:
    """Whether the engine is enabled and has what it needs (a key, and for Azure its address)."""
    if engine not in _enabled_list() or keys.key(SERVICE_OF[engine]) is None:
        return False
    return bool(keys.extra(SERVICE_OF[engine])) if engine == AZURE_VISION else True


def enable(engine: str) -> None:
    enabled = _enabled_list()
    if engine not in enabled:
        _write_enabled([*enabled, engine])


def disable(engine: str) -> None:
    _write_enabled([item for item in _enabled_list() if item != engine])


class Toggle:
    """One engine's on and off, with the names the setup panel uses for any feature that can be enabled."""

    def __init__(self, engine: str) -> None:
        self.engine = engine

    def is_installed(self) -> bool:
        return is_installed(self.engine)

    def enable(self) -> None:
        enable(self.engine)

    def disable(self) -> None:
        disable(self.engine)


def available_engines() -> list[str]:
    """The online OCR engines that can be used now."""
    return [engine for engine in ENGINES if is_installed(engine)]


# -- the picture ---------------------------------------------------------------------------------------


def _encode(image: Image.Image, as_jpeg: bool = False, limit: int | None = None) -> tuple[bytes, str]:
    """The picture as bytes and its type ("image/png" or "image/jpeg"), shrunk if it's large. With a
    limit, it is made smaller until it fits."""
    image = image.convert("RGB")
    if max(image.size) > _MAX_SIDE:
        scale = _MAX_SIDE / max(image.size)
        image = image.resize((max(1, round(image.width * scale)), max(1, round(image.height * scale))), Image.Resampling.LANCZOS)
    quality = 90
    while True:
        buffer = io.BytesIO()
        if as_jpeg:
            image.save(buffer, format="JPEG", quality=quality)
        else:
            image.save(buffer, format="PNG")
        data = buffer.getvalue()
        if limit is None or len(data) <= limit or (as_jpeg and quality <= 40):
            return data, "image/jpeg" if as_jpeg else "image/png"
        if as_jpeg:
            quality -= 15
        else:
            as_jpeg = True  # A picture too big as PNG is tried as JPEG, which is far smaller.


# -- asking the services -------------------------------------------------------------------------


def _fail(message: str) -> RuntimeError:
    return RuntimeError(message)


def _send(url: str, headers: dict, body: bytes, describe) -> object:
    request = urllib.request.Request(url, data=body, headers={"User-Agent": web.USER_AGENT, **headers})
    try:
        with web.urlopen(request, timeout=_TIMEOUT_SECONDS) as response:
            return json.load(response)
    except urllib.error.HTTPError as error:
        raise _fail(describe(error)) from error
    except (urllib.error.URLError, TimeoutError) as error:
        raise _fail(f"Couldn't reach the service{web.explain(error)}. Check your internet connection.") from error
    except ValueError as error:
        raise _fail("The service's answer wasn't what was expected.") from error


def _json_body(payload: dict) -> tuple[bytes, dict]:
    return json.dumps(payload).encode("utf-8"), {"Content-Type": "application/json"}


def _message_of(error: urllib.error.HTTPError) -> str:
    try:
        data = json.load(error)
    except (ValueError, OSError):
        return ""
    inner = data.get("error") if isinstance(data, dict) else None
    return str(inner.get("message", "")) if isinstance(inner, dict) else ""


def _describe_google(error: urllib.error.HTTPError) -> str:
    message = _message_of(error)
    if error.code == 400 and "key" in message.lower():
        return "Google says the key isn't valid. Check that all of it was copied."
    if error.code == 403:
        return (
            "Google refused the key. Check that the Cloud Vision API is turned on, that billing is set up, and "
            f"that the key is allowed to use it. Google said: {message or 'no reason given'}"
        )
    if error.code == 429:
        return "Google says there were too many requests. Try again in a moment."
    return f"Google Vision: {message or f'error {error.code}'}"


def _google_vision(image: Image.Image, key: str, _extra: str, language: str | None) -> str:
    data, _ = _encode(image)
    request = {"image": {"content": base64.b64encode(data).decode("ascii")}, "features": [{"type": "DOCUMENT_TEXT_DETECTION"}]}
    if language:
        request["imageContext"] = {"languageHints": [_GOOGLE_VISION_CODES.get(language) or google_languages.google_code(language)]}
    body, headers = _json_body({"requests": [request]})
    answer = _send("https://vision.googleapis.com/v1/images:annotate", {**headers, "X-goog-api-key": key}, body, _describe_google)
    try:
        first = answer["responses"][0]
        if "error" in first:
            raise _fail(f"Google Vision: {first['error'].get('message', 'error')}")
        return str(first.get("fullTextAnnotation", {}).get("text", ""))
    except (KeyError, IndexError, TypeError, AttributeError) as error:
        raise _fail("Google Vision's answer wasn't what was expected.") from error


def _describe_azure(error: urllib.error.HTTPError) -> str:
    if error.code == 401:
        return "Microsoft says the key isn't valid, or the address is wrong. Check both."
    if error.code == 403:
        return "Microsoft refused the key. The free amount for this month may be used up, or the key can't use Vision."
    if error.code == 429:
        return "Microsoft says there were too many requests. Try again in a moment."
    return f"Azure Vision: {_message_of(error) or f'error {error.code}'}"


def _azure_address(extra: str) -> str:
    """The address of the user's Azure Vision resource, if it is a Microsoft one."""
    address = extra.strip().rstrip("/")
    parsed = urllib.parse.urlparse(address)
    if parsed.scheme != "https" or not (parsed.hostname or "").endswith(_AZURE_HOSTS):
        raise _fail("The address must be the Endpoint from the Keys and Endpoint page, like https://name.cognitiveservices.azure.com")
    return f"https://{parsed.hostname}"


def _azure_vision(image: Image.Image, key: str, extra: str, _language: str | None) -> str:
    data, _ = _encode(image)
    url = f"{_azure_address(extra)}/computervision/imageanalysis:analyze?api-version=2024-02-01&features=read"
    answer = _send(url, {"Ocp-Apim-Subscription-Key": key, "Content-Type": "application/octet-stream"}, data, _describe_azure)
    try:
        lines = [str(line["text"]) for block in answer["readResult"]["blocks"] for line in block["lines"]]
    except (KeyError, TypeError) as error:
        if isinstance(answer, dict) and "readResult" in answer:
            return ""  # It read nothing: no blocks.
        raise _fail("Azure Vision's answer wasn't what was expected.") from error
    return "\n".join(lines)


def _describe_plain(name: str):
    def describe(error: urllib.error.HTTPError) -> str:
        if error.code in (401, 403):
            return f"{name} says the key isn't valid. Check that all of it was copied."
        if error.code == 429:
            return f"{name} says the free amount is used up, or there were too many requests."
        return f"{name}: error {error.code}"

    return describe


def _ocr_space(image: Image.Image, key: str, _extra: str, language: str | None) -> str:
    data, kind = _encode(image, as_jpeg=True, limit=_OCR_SPACE_LIMIT)
    boundary = uuid.uuid4().hex
    fields = {"language": _OCR_SPACE_CODES.get(language or "", "auto"), "OCREngine": "2", "isOverlayRequired": "false"}
    body = b""
    for name, value in fields.items():
        body += f'--{boundary}\r\nContent-Disposition: form-data; name="{name}"\r\n\r\n{value}\r\n'.encode()
    body += (
        f'--{boundary}\r\nContent-Disposition: form-data; name="file"; filename="picture.jpg"\r\n'
        f"Content-Type: {kind}\r\n\r\n"
    ).encode() + data + f"\r\n--{boundary}--\r\n".encode()
    answer = _send(
        "https://api.ocr.space/parse/image",
        {"apikey": key, "Content-Type": f"multipart/form-data; boundary={boundary}"},
        body,
        _describe_plain("OCR.space"),
    )
    try:
        if answer.get("IsErroredOnProcessing"):
            message = answer.get("ErrorMessage")
            raise _fail(f"OCR.space: {' '.join(message) if isinstance(message, list) else message or 'it could not read the picture'}")
        return "".join(str(item.get("ParsedText", "")) for item in answer.get("ParsedResults", [])).replace("\r\n", "\n")
    except AttributeError as error:
        raise _fail("OCR.space's answer wasn't what was expected.") from error


def _clean_ai_answer(text: str) -> str:
    text = text.strip()
    return "" if text.lower().strip(" .") in _NO_TEXT_ANSWERS else text


def _ai_vision(engine: str, image: Image.Image, key: str, _extra: str, language: str | None) -> str:
    """An AI model asked to read the picture. It goes through the same request code as the AI translators."""
    data, kind = _encode(image)
    encoded = base64.b64encode(data).decode("ascii")
    prompt = _PROMPT
    if _name_of(language):
        prompt += f" The text is in {_name_of(language)}."
    try:
        if engine == OPENAI_VISION:
            answer = ai_translators.send_openai(
                key, ai_translators.model_for(keys.OPENAI),
                [{"role": "user", "content": [
                    {"type": "text", "text": prompt},
                    {"type": "image_url", "image_url": {"url": f"data:{kind};base64,{encoded}"}},
                ]}],
            )
            return _clean_ai_answer(str(answer["choices"][0]["message"]["content"]))
        if engine == GEMINI_VISION:
            answer = ai_translators.send(
                keys.GEMINI,
                f"https://generativelanguage.googleapis.com/v1beta/models/{ai_translators.GEMINI_MODEL}:generateContent",
                {"x-goog-api-key": key},
                {
                    "contents": [{"role": "user", "parts": [{"text": prompt}, {"inline_data": {"mime_type": kind, "data": encoded}}]}],
                    "generationConfig": {"temperature": 0},
                },
            )
            return _clean_ai_answer("".join(str(part.get("text", "")) for part in answer["candidates"][0]["content"]["parts"]))
        if engine == CLAUDE_VISION:
            answer = ai_translators.send(
                keys.CLAUDE, "https://api.anthropic.com/v1/messages", {"x-api-key": key, "anthropic-version": "2023-06-01"},
                {
                    "model": ai_translators.CLAUDE_MODEL, "max_tokens": 2048, "temperature": 0,
                    "messages": [{"role": "user", "content": [
                        {"type": "image", "source": {"type": "base64", "media_type": kind, "data": encoded}},
                        {"type": "text", "text": prompt},
                    ]}],
                },
            )
            return _clean_ai_answer("".join(str(block.get("text", "")) for block in answer["content"] if block.get("type") == "text"))
        answer = ai_translators.send(
            keys.OLLAMA, ai_translators.OLLAMA_URL, {},
            {
                "model": key, "stream": False, "options": {"temperature": 0},
                "messages": [{"role": "user", "content": prompt, "images": [encoded]}],
            },
            model=key,
        )
        return _clean_ai_answer(str(answer["message"]["content"]))
    except ai_translators.TranslationError as error:
        raise _fail(str(error)) from error
    except (KeyError, IndexError, TypeError, AttributeError) as error:
        raise _fail("The AI model's answer wasn't what was expected.") from error


def _read(engine: str, image: Image.Image, key: str, extra: str, language: str | None = None) -> str:
    if engine == GOOGLE_VISION:
        return _google_vision(image, key, extra, language)
    if engine == AZURE_VISION:
        return _azure_vision(image, key, extra, language)
    if engine == OCR_SPACE:
        return _ocr_space(image, key, extra, language)
    return _ai_vision(engine, image, key, extra, language)


def recognize(engine: str, image: Image.Image, language: str | None = None) -> str:
    """The text in the picture, read over the internet (or by Ollama on this computer). Slow. language is a
    code from languages(engine) that tells the service what the text is written in (None: it finds out by itself).
    Raises RuntimeError with a readable message."""
    service = SERVICE_OF[engine]
    key = keys.key(service)
    if key is None or engine not in _enabled_list():
        raise _fail(f"{LABELS[engine]} isn't set up. Set it up in Add-ons.")
    text = _read(engine, image, key, keys.extra(service), language if language in dict(languages(engine)) else None)
    return text.strip()


def test(engine: str, key: str, extra: str = "") -> str:
    """Slow. Has the engine read a small picture with the word "Hello", to see that the key works: a
    sentence saying what it read. Raises RuntimeError with a readable message."""
    from PIL import ImageDraw, ImageFont

    picture = Image.new("RGB", (260, 90), "white")
    draw = ImageDraw.Draw(picture)
    try:
        font = ImageFont.truetype("arial.ttf", 48)
    except OSError:
        font = ImageFont.load_default()
    draw.text((20, 18), "Hello", fill="black", font=font)
    text = _read(engine, picture, key.strip(), extra).strip()
    return f'{LABELS[engine].split(" (")[0]} read "{text}" in a test picture.' if text else "It answered, but read nothing in the test picture."
