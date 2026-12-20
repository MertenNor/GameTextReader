"""Translating with an AI model: OpenAI's, Google's Gemini, Anthropic's Claude, or one on this computer
through Ollama. They need a key from the service (Ollama needs the name of a model instead), kept
apart from the app's settings in services/system/secret_store.py, and the text they translate is sent to the
service (Ollama keeps it on this computer). No Qt/UI code here: callers hand translate() a text and
the names of the languages, and get the text back, or a TranslationError that says why not.

An AI model can be told what the text is (a game menu, a story), which helps with single words that
mean different things in different places. That is the one thing the other translators can't do.
"""
import json
import urllib.error
import urllib.request

from services.translation import online_translators as keys
from services.system import web
from services.translation.translation_error import TranslationError

# The models used. Each is a small, fast and cheap one of its service's, which is plenty for translating.
OPENAI_MODEL = "gpt-6-luna"
GEMINI_MODEL = "gemini-flash-latest"
CLAUDE_MODEL = "claude-haiku-5-5"

# The model each service uses until another is picked.
DEFAULT_MODELS = {keys.OPENAI: OPENAI_MODEL, keys.GEMINI: GEMINI_MODEL, keys.CLAUDE: CLAUDE_MODEL}
# Models that can be picked for translating, per service (any other name can be typed in too), the newest version
# first (the order the dropdown shows). That order has nothing to do with which one is the default.
MODEL_CHOICES = {
    keys.OPENAI: ["gpt-6.1-terra", "gpt-6.1-sol", "gpt-6-astra", OPENAI_MODEL],
    keys.GEMINI: ["gemini-3.8-flash", "gemini-3.5-flash-lite", "gemini-3.1-pro-preview", GEMINI_MODEL],
    keys.CLAUDE: ["claude-opus-5-5", "claude-sonnet-5-5", CLAUDE_MODEL],
}
_chosen_models: dict[str, str] = {}


def model_for(service: str) -> str:
    """The model that translates for this service: the one picked, else its default."""
    return _chosen_models.get(service) or DEFAULT_MODELS[service]


def set_model(service: str, model: str) -> None:
    """Picks the model (an empty name goes back to the default)."""
    if model.strip() and model.strip() != DEFAULT_MODELS[service]:
        _chosen_models[service] = model.strip()
    else:
        _chosen_models.pop(service, None)


def chosen_models() -> dict[str, str]:
    return dict(_chosen_models)


def load_models(data: dict) -> None:
    _chosen_models.clear()
    for service, model in (data or {}).items():
        if service in MODEL_CHOICES and isinstance(model, str):
            set_model(service, model)
OLLAMA_URL = "http://localhost:11434/api/chat"
SERVICES = (keys.OPENAI, keys.GEMINI, keys.CLAUDE, keys.OLLAMA)
# A text longer than this (in characters) is sent in parts, so one answer never runs out of room.
_MAX_CHARACTERS = 3000
_TIMEOUT_SECONDS = 60
_NAMES = {keys.OPENAI: "OpenAI", keys.GEMINI: "Gemini", keys.CLAUDE: "Claude", keys.OLLAMA: "Ollama"}


def instructions(source: str, target: str, hint: str) -> str:
    """What the model is told to do."""
    text = (
        f"You translate text that a screen reader reads from a screen. Translate the user's text from {source} "
        f"to {target}. Keep numbers, names and line breaks as they are. Answer with only the translation: "
        "no notes, no quotes, nothing else. If the text is only a word or two, translate those words."
    )
    if hint.strip():
        text += f" The text comes from: {hint.strip()}."
    return text


def _parts(text: str) -> list[str]:
    """The text in parts that fit: whole, or cut at line ends and spaces when very long."""
    if len(text) <= _MAX_CHARACTERS:
        return [text]
    parts, current = [], ""
    for line in text.splitlines(keepends=True):
        if current and len(current) + len(line) > _MAX_CHARACTERS:
            parts.append(current)
            current = ""
        current += line
    return parts + ([current] if current.strip() else [])


def _message_of(error: urllib.error.HTTPError) -> tuple[str, str]:
    """(the message, the code) a service gives with an error, as far as it says."""
    try:
        data = json.load(error)
    except (ValueError, OSError):
        return "", ""
    inner = data.get("error") if isinstance(data, dict) else None
    if isinstance(inner, dict):
        return str(inner.get("message", "")), str(inner.get("code") or inner.get("type") or inner.get("status") or "")
    if isinstance(inner, str):
        return inner, ""
    return "", ""


def _describe(service: str, error: urllib.error.HTTPError, model: str = "") -> str:
    name = _NAMES[service]
    message, code = _message_of(error)
    if error.code in (401, 403) or "api key not valid" in message.lower():
        return f"{name} says the key isn't valid, or it isn't allowed to do this. Check that all of it was copied."
    if error.code == 402 or code == "insufficient_quota":
        return f"{name} says there is no credit left on the account. Add credit, or raise its spending limit, on {name}'s website."
    if error.code == 429:
        return f"{name} says there were too many requests, or the limit is reached. Try again in a moment."
    if error.code == 404 and service == keys.OLLAMA:
        return f'Ollama does not have the model "{model}". In a terminal, run: ollama pull {model}'
    return f"{name}: {message or f'error {error.code}'}"


def describe_error(service: str, error: urllib.error.HTTPError, model: str = "") -> str:
    """In words, why a service refused a request (also used for OpenAI's voices)."""
    return _describe(service, error, model)


def _send(service: str, url: str, headers: dict, payload: dict, model: str = "") -> dict:
    request = urllib.request.Request(
        url,
        data=json.dumps(payload).encode("utf-8"),
        headers={"Content-Type": "application/json", "User-Agent": web.USER_AGENT, **headers},
    )
    try:
        with web.urlopen(request, timeout=_TIMEOUT_SECONDS) as response:
            return json.load(response)
    except urllib.error.HTTPError as error:
        refused = TranslationError(_describe(service, error, model))
        refused.status = error.code
        raise refused from error
    except (urllib.error.URLError, TimeoutError) as error:
        if service == keys.OLLAMA:
            raise TranslationError("Couldn't reach Ollama. Is the Ollama program running? Start it and try again.") from error
        raise TranslationError(f"Couldn't reach {_NAMES[service]}{web.explain(error)}. Check your internet connection.") from error
    except ValueError as error:
        raise TranslationError(f"{_NAMES[service]}'s answer wasn't what was expected.") from error


# Also used for reading pictures (see online_ocr), which goes through the same requests.
send = _send


def send_openai(key: str, model: str, messages: list) -> dict:
    """A chat request to OpenAI. The older GPT-4 models are asked for the same answer every time (temperature 0);
    the newer ones may refuse that, and think before answering unless told not to, so they are told not to. If
    OpenAI turns the extra down (a 400), the request is made again without it."""
    url = "https://api.openai.com/v1/chat/completions"
    headers = {"Authorization": f"Bearer {key}"}
    extra = {"temperature": 0} if model.startswith(("gpt-3", "gpt-4")) else {"reasoning_effort": "none"}
    try:
        return _send(keys.OPENAI, url, headers, {"model": model, "messages": messages, **extra})
    except TranslationError as error:
        if getattr(error, "status", None) != 400:
            raise
    return _send(keys.OPENAI, url, headers, {"model": model, "messages": messages})


def _ask(service: str, key: str, system: str, text: str) -> str:
    """One part of the text translated by one service."""
    try:
        if service == keys.OPENAI:
            answer = send_openai(
                key, model_for(service), [{"role": "system", "content": system}, {"role": "user", "content": text}]
            )
            return str(answer["choices"][0]["message"]["content"])
        if service == keys.GEMINI:
            answer = _send(
                service,
                f"https://generativelanguage.googleapis.com/v1beta/models/{model_for(service)}:generateContent",
                {"x-goog-api-key": key},
                {
                    "systemInstruction": {"parts": [{"text": system}]},
                    "contents": [{"role": "user", "parts": [{"text": text}]}],
                    "generationConfig": {"temperature": 0},
                },
            )
            return "".join(str(part.get("text", "")) for part in answer["candidates"][0]["content"]["parts"])
        if service == keys.CLAUDE:
            answer = _send(
                service,
                "https://api.anthropic.com/v1/messages",
                {"x-api-key": key, "anthropic-version": "2023-06-01"},
                {
                    "model": model_for(service),
                    "max_tokens": 2048,
                    "temperature": 0,
                    "system": system,
                    "messages": [{"role": "user", "content": text}],
                },
            )
            return "".join(str(block.get("text", "")) for block in answer["content"] if block.get("type") == "text")
        answer = _send(
            service,
            OLLAMA_URL,
            {},
            {
                "model": key,
                "stream": False,
                "options": {"temperature": 0},
                "messages": [{"role": "system", "content": system}, {"role": "user", "content": text}],
            },
            model=key,
        )
        return str(answer["message"]["content"])
    except (KeyError, IndexError, TypeError, AttributeError) as error:
        raise TranslationError(f"{_NAMES[service]}'s answer wasn't what was expected.") from error


def translate(service: str, text: str, source_name: str, target_name: str, hint: str = "") -> str:
    """The text in the other language. Slow. source_name and target_name are the languages in words
    ("Japanese"), hint says what the text is (or ""). Raises TranslationError."""
    key = keys.key(service)
    if key is None:
        raise TranslationError(f"{_NAMES[service]} has no {'model' if service == keys.OLLAMA else 'key'} set up.")
    system = instructions(source_name, target_name, hint)
    answers = [_ask(service, key, system, part).strip() for part in _parts(text)]
    return "\n".join(answer for answer in answers if answer)


def test(service: str, key: str) -> str:
    """Slow. Translates a word with the key (for Ollama, the model), to see that it works: a sentence
    saying so. Raises TranslationError."""
    system = instructions("English", "French", "")
    answer = _ask(service, key.strip(), system, "Hello").strip()
    return f'{_NAMES[service]} translated "Hello" to "{answer}".'
