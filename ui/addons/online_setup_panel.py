"""Set Up an online service (Google Translate and voices, DeepL, Microsoft Translator, OpenAI, Gemini,
Claude, Ollama, Azure voices, ElevenLabs): a panel that slides in over the Add-ons page with the steps to
get a key from the service, and the place to paste it. A service's translator and its voices (Google's,
OpenAI's) use the same key. It only shows and asks; keeping the key and using it happen in
services/translation/online_translators.py, services/translation/translation_service.py, services/translation/ai_translators.py and
services/speech/online_voices.py."""
import sys
import threading
from dataclasses import dataclass

from PySide6.QtCore import Qt, QUrl, Signal
from PySide6.QtGui import QAccessible, QAccessibleAnnouncementEvent, QDesktopServices
from PySide6.QtWidgets import (
    QFrame,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QMessageBox,
    QPushButton,
    QVBoxLayout,
    QWidget,
)

from services.ocr import online_ocr
from services.speech import online_voices
from services.translation import ai_translators, online_translators
from services.translation import translation_service as translation
from services.translation.translation_error import TranslationError
from ui.constants import (
    DANGER_BUTTON_STYLE,
    ERROR_TEXT_STYLE,
    SECONDARY_TEXT_STYLE,
    SUCCESS_TEXT_STYLE,
)
from ui.widgets.linkify import linkify

TRANSLATE, VOICES, DEEPL, MICROSOFT = "translate", "voices", "deepl", "microsoft"
OPENAI, OPENAI_VOICES, GEMINI, CLAUDE, OLLAMA = "openai", "openai_voices", "gemini", "claude", "ollama"
AZURE_VOICES, ELEVENLABS_VOICES = "azure_voices", "elevenlabs_voices"
# The engines that read a picture (see online_ocr): their names here are the engines' own.
GOOGLE_VISION, AZURE_VISION, OCR_SPACE = online_ocr.GOOGLE_VISION, online_ocr.AZURE_VISION, online_ocr.OCR_SPACE
OPENAI_VISION, GEMINI_VISION, CLAUDE_VISION, OLLAMA_VISION = (
    online_ocr.OPENAI_VISION,
    online_ocr.GEMINI_VISION,
    online_ocr.CLAUDE_VISION,
    online_ocr.OLLAMA_VISION,
)
CLOUD_URL = "https://console.cloud.google.com/"
API_PAGE_URL = "https://console.cloud.google.com/apis/library/translate.googleapis.com"
VOICES_API_PAGE_URL = "https://console.cloud.google.com/apis/library/texttospeech.googleapis.com"
KEYS_PAGE_URL = "https://console.cloud.google.com/apis/credentials"
QUOTAS_URL = "https://console.cloud.google.com/apis/api/translate.googleapis.com/quotas"
METRICS_URL = "https://console.cloud.google.com/apis/api/translate.googleapis.com/metrics"
VOICES_METRICS_URL = "https://console.cloud.google.com/apis/api/texttospeech.googleapis.com/metrics"
BILLING_URL = "https://console.cloud.google.com/billing"
BUDGETS_URL = "https://console.cloud.google.com/billing/budgets"
PRICING_URL = "https://cloud.google.com/translate/pricing"
VOICES_PRICING_URL = "https://cloud.google.com/text-to-speech/pricing"
DEEPL_API_URL = "https://www.deepl.com/pro-api"
DEEPL_KEYS_URL = "https://www.deepl.com/your-account/keys"
DEEPL_USAGE_URL = "https://www.deepl.com/your-account/usage"
DEEPL_PRICING_URL = "https://www.deepl.com/pro#developer"
AZURE_URL = "https://portal.azure.com/"
AZURE_COSTS_URL = "https://portal.azure.com/#view/Microsoft_Azure_CostManagement/Menu/~/costanalysis"
AZURE_CREATE_URL = "https://portal.azure.com/#create/Microsoft.CognitiveServicesTextTranslation"
AZURE_SPEECH_CREATE_URL = "https://portal.azure.com/#create/Microsoft.CognitiveServicesSpeechServices"
AZURE_PRICING_URL = "https://azure.microsoft.com/pricing/details/cognitive-services/translator/"
AZURE_SPEECH_PRICING_URL = "https://azure.microsoft.com/pricing/details/cognitive-services/speech-services/"
OPENAI_URL = "https://platform.openai.com/"
OPENAI_KEYS_URL = "https://platform.openai.com/api-keys"
OPENAI_BILLING_URL = "https://platform.openai.com/settings/organization/billing/overview"
OPENAI_LIMITS_URL = "https://platform.openai.com/settings/organization/limits"
OPENAI_USAGE_URL = "https://platform.openai.com/usage"
OPENAI_PRICING_URL = "https://openai.com/api/pricing/"
GEMINI_KEYS_URL = "https://aistudio.google.com/apikey"
GEMINI_USAGE_URL = "https://aistudio.google.com/usage"
GEMINI_PRICING_URL = "https://ai.google.dev/pricing"
CLAUDE_URL = "https://console.anthropic.com/"
CLAUDE_KEYS_URL = "https://console.anthropic.com/settings/keys"
CLAUDE_BILLING_URL = "https://console.anthropic.com/settings/billing"
CLAUDE_LIMITS_URL = "https://console.anthropic.com/settings/limits"
CLAUDE_USAGE_URL = "https://console.anthropic.com/settings/cost"
CLAUDE_PRICING_URL = "https://www.anthropic.com/pricing#api"
OLLAMA_DOWNLOAD_URL = "https://ollama.com/download"
OLLAMA_MODELS_URL = "https://ollama.com/library"
ELEVENLABS_URL = "https://elevenlabs.io/"
ELEVENLABS_KEYS_URL = "https://elevenlabs.io/app/settings/api-keys"
ELEVENLABS_USAGE_URL = "https://elevenlabs.io/app/subscription"
ELEVENLABS_PRICING_URL = "https://elevenlabs.io/pricing"
VISION_API_URL = "https://console.cloud.google.com/apis/library/vision.googleapis.com"
VISION_METRICS_URL = "https://console.cloud.google.com/apis/api/vision.googleapis.com/metrics"
VISION_PRICING_URL = "https://cloud.google.com/vision/pricing"
AZURE_VISION_CREATE_URL = "https://portal.azure.com/#create/Microsoft.CognitiveServicesComputerVision"
AZURE_VISION_PRICING_URL = "https://azure.microsoft.com/pricing/details/cognitive-services/computer-vision/"
OCR_SPACE_KEY_URL = "https://ocr.space/ocrapi/freekey"
OCR_SPACE_URL = "https://ocr.space/ocrapi"
GEMINI_OCR_URL = "https://aistudio.google.com/apikey"

# Shown in black, with the words that matter in bold (rich text).
DISCLAIMER = (
    "Using an online service is <b>your own choice</b>, with <b>your own account and key</b>. "
    "The developer of GameTextReader is <b>not responsible</b> for any <b>charges or billing</b> from the "
    "service, or for what it does with <b>the text you send</b>. "
    "The usage count is only a help and <b>can be wrong</b>: check your usage on the service's website."
)

_GOOGLE_START = [
    ("Open the Google Cloud website and sign in with a Google account.", ("Open Google Cloud", CLOUD_URL)),
    ("Make a project: press the project list at the top, then New Project, then Create.", None),
    ("Turn on billing: open the menu, press Billing, and add a payment card.", None),
]
_OPENAI_STEPS = [
    ("Open OpenAI's platform and sign in, or make an account.", ("Open OpenAI", OPENAI_URL)),
    (
        "Add some credit: Settings, Billing, Add payment details, then add a small amount like 5 dollars. "
        "OpenAI works from credit you have paid in.",
        ("Open Billing", OPENAI_BILLING_URL),
    ),
    (
        "Set a limit so it can't cost more than you want (recommended): Settings, Limits, and set a monthly "
        "budget. OpenAI stops the service when it is reached.",
        ("Open Limits", OPENAI_LIMITS_URL),
    ),
    ("Make the key: API keys, Create new secret key. Copy the key at once: OpenAI shows it only once.", ("Open the Keys page", OPENAI_KEYS_URL)),
]
_OPENAI_LINKS = [("Open Usage", OPENAI_USAGE_URL), ("Open OpenAI's Price List", OPENAI_PRICING_URL)]


# The keys that more than one thing uses (translating, voices, reading pictures): deleting one turns them all off.
_SHARED_KEYS = (online_translators.GOOGLE, online_translators.OPENAI, online_translators.GEMINI, online_translators.CLAUDE)


@dataclass(frozen=True)
class _Service:
    title: str
    intro: str
    # What it is called in a sentence.
    what: str
    # Which key it uses (see online_translators).
    engine: str
    # (the step, the button that goes with it: its label and address)
    steps: list
    # Where to look at the real usage later, as (the button, its address).
    usage_links: list
    # Asks the service to do something small with a key (and region), to see that it works: gives a
    # sentence saying so. Raises TranslationError.
    test: object
    # Whether it also needs a region (Microsoft's and Azure's).
    has_region: bool = False
    # For the voices of an online voice engine: its id in online_voices.
    voice_engine: str | None = None
    # For an engine that reads pictures: its id in online_ocr.
    ocr_engine: str | None = None
    # What the second box asks for, when there is one (Microsoft's region, Azure Vision's address).
    extra_hint: str = "Region, like westeurope"
    # What the box takes, and whether it is hidden like a password (Ollama's is a model name).
    key_label: str = "key"
    secret: bool = True


def _test_translate(key: str, _region: str) -> str:
    return f'Google translated "Hello" to "{translation.test_google_key(key)}".'


def _test_voices(engine: str):
    def test(key: str, region: str) -> str:
        try:
            return online_voices.ENGINES[engine].test_key(key, region) if engine != "google" else f"Google has {online_voices.ENGINES[engine].test_key(key)}."
        except OSError as error:
            raise TranslationError(str(error)) from error

    return test


def _test_deepl(key: str, _region: str) -> str:
    return online_translators.deepl_test(key)


def _test_microsoft(key: str, region: str) -> str:
    return online_translators.microsoft_test(key, region)


def _test_ocr(engine: str):
    def test(key: str, extra: str) -> str:
        try:
            return online_ocr.test(engine, key, extra)
        except RuntimeError as error:
            raise TranslationError(str(error)) from error

    return test


def _test_ai(service: str):
    return lambda key, _region: ai_translators.test(service, key)


SERVICES = {
    TRANSLATE: _Service(
        title="Set Up Google Translate",
        what="Google Translate",
        intro=(
            "Google Translate needs a key from Google. It's free for the first 500,000 characters a month. "
            "Google asks for a payment card to switch it on, and only charges if you go over. "
            "The text you scan is sent to Google. Google voices and Google Vision use the same key, so once "
            "it is set up here they can use it too. "
            "Each one still has to be enabled in Google Cloud (its own API turned on) before it works."
        ),
        engine=online_translators.GOOGLE,
        steps=[
            *_GOOGLE_START,
            (
                "Turn on the translator: menu, APIs & Services, Library. Search for \"Cloud Translation API\" "
                "and press Enable.",
                ("Open the API page", API_PAGE_URL),
            ),
            (
                "Make the key: APIs & Services, Credentials, Create credentials, API key. Copy the key.",
                ("Open the Keys page", KEYS_PAGE_URL),
            ),
            (
                "Limit the key (recommended): press the key, under API restrictions pick \"Cloud Translation API\", "
                "then Save.",
                None,
            ),
            (
                "Set a limit so it can't cost money (recommended): menu, APIs & Services, Cloud Translation API, "
                "Quotas. Find the limit for characters per day and lower it to 15,000. That stays under the free "
                "500,000 a month, and Google stops translating for the day when it's reached. Without a limit, "
                "Google charges for what goes over. A budget alert in Billing only sends an email: it does not stop "
                "the charges.",
                ("Open the Quotas page", QUOTAS_URL),
            ),
        ],
        usage_links=[
            ("Open Usage (Metrics)", METRICS_URL),
            ("Open Billing", BILLING_URL),
            ("Open Google's Price List", PRICING_URL),
        ],
        test=_test_translate,
    ),
    VOICES: _Service(
        title="Set Up Google Voices",
        what="Google voices",
        intro=(
            "Google voices use the same key as Google Translate, so if you already have one, use it here. "
            "The voices service still has to be enabled in Google Cloud (its own API turned on) before it works. "
            "Each kind of voice has a free amount a month (Standard voices have the most), and Google asks "
            "for a payment card to switch it on. The text you read with these voices is sent to Google."
        ),
        engine=online_translators.GOOGLE,
        steps=[
            *_GOOGLE_START,
            (
                "Turn on the voices: menu, APIs & Services, Library. Search for \"Cloud Text-to-Speech API\" "
                "and press Enable.",
                ("Open the API page", VOICES_API_PAGE_URL),
            ),
            (
                "Make a key, or use the one you made for Google Translate: APIs & Services, Credentials, "
                "Create credentials, API key. Copy the key. If the key has API restrictions, add "
                "\"Cloud Text-to-Speech API\" to them.",
                ("Open the Keys page", KEYS_PAGE_URL),
            ),
            (
                "Know the limit: for voices, Google has no limit for characters a day, only for requests a "
                "minute, so nothing in Google Cloud can stop the charges. The count in this app is your "
                "warning: it pops up at 80%, 90% and 95% of a kind of voice's free amount. A budget alert in "
                "Billing sends an email too, but it does not stop the charges either. Standard voices have "
                "the most free (4 million characters a month), so they are the safest.",
                ("Open Budget Alerts", BUDGETS_URL),
            ),
        ],
        usage_links=[
            ("Open Usage (Metrics)", VOICES_METRICS_URL),
            ("Open Billing", BILLING_URL),
            ("Open Google's Price List", VOICES_PRICING_URL),
        ],
        test=_test_voices("google"),
        voice_engine="google",
    ),
    DEEPL: _Service(
        title="Set Up DeepL",
        what="DeepL",
        intro=(
            "DeepL has very good translations for about 30 languages. Its free plan allows 500,000 characters a "
            "month, and on that plan DeepL stops translating when the limit is reached instead of charging you "
            "(check this on DeepL's site). It asks for a payment card to sign up. The text you scan is sent to DeepL."
        ),
        engine=online_translators.DEEPL,
        steps=[
            (
                "Open DeepL's page for developers and press Sign up for free. Pick DeepL API Free, make an account "
                "and finish signing up.",
                ("Open DeepL API", DEEPL_API_URL),
            ),
            (
                "Open your account's API Keys tab and copy the key. A free key ends with :fx.",
                ("Open the Keys page", DEEPL_KEYS_URL),
            ),
        ],
        usage_links=[
            ("Open DeepL Usage", DEEPL_USAGE_URL),
            ("Open DeepL's Price List", DEEPL_PRICING_URL),
        ],
        test=_test_deepl,
    ),
    MICROSOFT: _Service(
        title="Set Up Microsoft Translator",
        what="Microsoft Translator",
        intro=(
            "Microsoft Translator is part of Microsoft Azure. Its free tier (F0) allows 2,000,000 characters a "
            "month, and on that tier Microsoft stops translating when the limit is reached instead of charging "
            "you (check this on Microsoft's site). Azure asks for a payment card to sign up. The text you scan "
            "is sent to Microsoft."
        ),
        engine=online_translators.MICROSOFT,
        steps=[
            ("Open the Azure portal and sign in with a Microsoft account.", ("Open Azure", AZURE_URL)),
            (
                "Make the translator: press Create a resource, search for \"Translator\" and press Create. Pick a "
                "resource group (make a new one if you have none), a region near you and a name, and for the "
                "pricing tier pick Free F0. Then press Review + create, and Create.",
                ("Open Create Translator", AZURE_CREATE_URL),
            ),
            (
                "When it's made, open it, then Keys and Endpoint in the left list. Copy KEY 1, and also the "
                "Location/Region (something like westeurope).",
                None,
            ),
        ],
        usage_links=[
            ("Open Usage and Costs", AZURE_COSTS_URL),
            ("Open Microsoft's Price List", AZURE_PRICING_URL),
        ],
        test=_test_microsoft,
        has_region=True,
    ),
    OPENAI: _Service(
        title="Set Up OpenAI Translation",
        what="OpenAI translation",
        intro=(
            "OpenAI, the makers of ChatGPT, can translate with its AI models. You can tell it what the text is "
            "(a game menu, say), which helps with single words. There is no free amount: you pay a small price for "
            "what you use, and translating costs very little. The text you scan is sent to OpenAI."
        ),
        engine=online_translators.OPENAI,
        steps=_OPENAI_STEPS,
        usage_links=_OPENAI_LINKS,
        test=_test_ai(online_translators.OPENAI),
    ),
    OPENAI_VOICES: _Service(
        title="Set Up OpenAI Voices",
        what="OpenAI voices",
        intro=(
            "OpenAI's voices use the same key as OpenAI translation, so if you already have one, use it here. "
            "There is no free amount: you pay for every character that is spoken, which adds up faster than "
            "translating does. The text you read with these voices is sent to OpenAI."
        ),
        engine=online_translators.OPENAI,
        steps=_OPENAI_STEPS,
        usage_links=_OPENAI_LINKS,
        test=_test_voices("openai"),
        voice_engine="openai",
    ),
    GEMINI: _Service(
        title="Set Up Gemini",
        what="Gemini",
        intro=(
            "Gemini is Google's AI. It can translate, and you can tell it what the text is (a game menu, say). "
            "It has a free tier with limits on how much you can send each minute and day, so a read that goes "
            "over just has to wait. Note that on the free tier Google may use what you send to improve its "
            "products. The text you scan is sent to Google."
        ),
        engine=online_translators.GEMINI,
        steps=[
            (
                "Open Google AI Studio and sign in with a Google account. Press Create API key (pick or make a "
                "project if it asks), and copy the key.",
                ("Open AI Studio Keys", GEMINI_KEYS_URL),
            ),
        ],
        usage_links=[("Open Usage", GEMINI_USAGE_URL), ("Open Google's Price List", GEMINI_PRICING_URL)],
        test=_test_ai(online_translators.GEMINI),
    ),
    CLAUDE: _Service(
        title="Set Up Claude",
        what="Claude",
        intro=(
            "Claude is Anthropic's AI. It can translate, and you can tell it what the text is (a game menu, say). "
            "There is no free amount: you pay a small price for what you use, and translating costs very little. "
            "The text you scan is sent to Anthropic."
        ),
        engine=online_translators.CLAUDE,
        steps=[
            ("Open Anthropic's console and sign in, or make an account.", ("Open the Console", CLAUDE_URL)),
            (
                "Add some credit: Settings, Billing, then add a small amount like 5 dollars.",
                ("Open Billing", CLAUDE_BILLING_URL),
            ),
            (
                "Set a limit so it can't cost more than you want (recommended): Settings, Limits, and set a "
                "monthly spend limit.",
                ("Open Limits", CLAUDE_LIMITS_URL),
            ),
            ("Make the key: Settings, API Keys, Create Key. Copy the key at once: it is shown only once.", ("Open the Keys page", CLAUDE_KEYS_URL)),
        ],
        usage_links=[("Open Usage and Cost", CLAUDE_USAGE_URL), ("Open Anthropic's Price List", CLAUDE_PRICING_URL)],
        test=_test_ai(online_translators.CLAUDE),
    ),
    OLLAMA: _Service(
        title="Set Up Ollama",
        what="Ollama",
        intro=(
            "Ollama runs AI models on your own computer: nothing goes over the internet, and it costs nothing. It "
            "needs a fairly strong computer, a few GB of space for the model, and the first translation is slow. "
            "You can tell it what the text is (a game menu, say)."
        ),
        engine=online_translators.OLLAMA,
        steps=[
            ("Install Ollama and start it. It keeps running in the background.", ("Open the Ollama download", OLLAMA_DOWNLOAD_URL)),
            (
                "Get a model: open Command Prompt and type  ollama pull qwen2.5:7b  and press Enter. That model is "
                "about 4.7 GB and translates many languages well. A smaller one is qwen2.5:3b, which is weaker.",
                ("See other models", OLLAMA_MODELS_URL),
            ),
        ],
        usage_links=[("Open Ollama's Models", OLLAMA_MODELS_URL)],
        test=_test_ai(online_translators.OLLAMA),
        key_label="model name",
        secret=False,
    ),
    AZURE_VOICES: _Service(
        title="Set Up Azure Voices",
        what="Azure voices",
        intro=(
            "Microsoft Azure's voices cover many languages and sound very good. The free tier (F0) of the Speech "
            "service allows 500,000 characters a month, and on it Microsoft stops at the limit instead of charging "
            "you (check this on Microsoft's site). Azure asks for a payment card to sign up. The text you read with "
            "these voices is sent to Microsoft. Speech is a different Azure resource from Translator, so it has a "
            "key of its own."
        ),
        engine=online_translators.AZURE_SPEECH,
        steps=[
            ("Open the Azure portal and sign in with a Microsoft account.", ("Open Azure", AZURE_URL)),
            (
                "Make the speech service: press Create a resource, search for \"Speech\" and press Create. Pick a "
                "resource group, a region near you and a name, and for the pricing tier pick Free F0. Then press "
                "Review + create, and Create.",
                ("Open Create Speech", AZURE_SPEECH_CREATE_URL),
            ),
            (
                "When it's made, open it, then Keys and Endpoint in the left list. Copy KEY 1, and also the "
                "Location/Region (something like westeurope).",
                None,
            ),
        ],
        usage_links=[("Open Usage and Costs", AZURE_COSTS_URL), ("Open Microsoft's Price List", AZURE_SPEECH_PRICING_URL)],
        test=_test_voices("azure"),
        has_region=True,
        voice_engine="azure",
    ),
    ELEVENLABS_VOICES: _Service(
        title="Set Up ElevenLabs Voices",
        what="ElevenLabs voices",
        intro=(
            "ElevenLabs has very natural voices that read many languages. Its free plan allows about 10,000 "
            "characters a month, and on it ElevenLabs stops at the limit instead of charging you (check this on "
            "ElevenLabs' site). The text you read with these voices is sent to ElevenLabs."
        ),
        engine=online_translators.ELEVENLABS,
        steps=[
            ("Open ElevenLabs and sign up, or sign in.", ("Open ElevenLabs", ELEVENLABS_URL)),
            ("Open your profile's API Keys, make a key and copy it.", ("Open the Keys page", ELEVENLABS_KEYS_URL)),
        ],
        usage_links=[("Open Usage", ELEVENLABS_USAGE_URL), ("Open ElevenLabs' Price List", ELEVENLABS_PRICING_URL)],
        test=_test_voices("elevenlabs"),
        voice_engine="elevenlabs",
    ),
    GOOGLE_VISION: _Service(
        title="Set Up Google Vision",
        what="Google Vision",
        intro=(
            "Google Vision reads the text in a picture very well, in many languages. It uses the same key as Google "
            "Translate, so if you already have one, use it here. Important: Cloud Vision is its own switch in Google "
            "Cloud. A key that already works for Translate or voices is refused by Vision until you turn on the "
            "\"Cloud Vision API\" for the project the key belongs to (the \"Turn on the reader\" step below). The first 1,000 pictures a month are free, and Google "
            "asks for a payment card to switch it on. Each picture you read is sent to Google over the internet, which is "
            "slower than reading on this computer. Google has no limit you can set that stops the charges, so the count "
            "in this app is your warning."
        ),
        engine=online_translators.GOOGLE,
        steps=[
            *_GOOGLE_START,
            (
                "Turn on the reader: menu, APIs & Services, Library. Search for \"Cloud Vision API\" and press Enable.",
                ("Open the API page", VISION_API_URL),
            ),
            (
                "Make a key, or use the one you made for Google Translate: APIs & Services, Credentials, Create "
                "credentials, API key. Copy the key. If the key has API restrictions, add \"Cloud Vision API\" to them.",
                ("Open the Keys page", KEYS_PAGE_URL),
            ),
        ],
        usage_links=[("Open Usage (Metrics)", VISION_METRICS_URL), ("Open Billing", BILLING_URL), ("Open Google's Price List", VISION_PRICING_URL)],
        test=_test_ocr(GOOGLE_VISION),
        ocr_engine=GOOGLE_VISION,
    ),
    AZURE_VISION: _Service(
        title="Set Up Azure Vision",
        what="Azure Vision",
        intro=(
            "Microsoft Azure's Vision service reads the text in a picture well, in many languages. Its free tier (F0) "
            "allows about 5,000 pictures a month, and on it Microsoft stops at the limit instead of charging you (check "
            "this on Microsoft's site). Azure asks for a payment card to sign up. Each picture you read is sent to "
            "Microsoft over the internet, which is slower than reading on this computer."
        ),
        engine=online_translators.AZURE_VISION,
        steps=[
            ("Open the Azure portal and sign in with a Microsoft account.", ("Open Azure", AZURE_URL)),
            (
                "Make the reader: press Create a resource, search for \"Computer Vision\" and press Create. Pick a "
                "resource group, a region near you and a name, and for the pricing tier pick Free F0. Then press Review "
                "+ create, and Create.",
                ("Open Create Vision", AZURE_VISION_CREATE_URL),
            ),
            (
                "When it's made, open it, then Keys and Endpoint in the left list. Copy KEY 1, and also the Endpoint "
                "(an address like https://name.cognitiveservices.azure.com).",
                None,
            ),
        ],
        usage_links=[("Open Usage and Costs", AZURE_COSTS_URL), ("Open Microsoft's Price List", AZURE_VISION_PRICING_URL)],
        test=_test_ocr(AZURE_VISION),
        has_region=True,
        ocr_engine=AZURE_VISION,
        extra_hint="Endpoint, like https://name.cognitiveservices.azure.com",
    ),
    OCR_SPACE: _Service(
        title="Set Up OCR.space",
        what="OCR.space",
        intro=(
            "OCR.space is a free service that reads the text in a picture. Its free key allows 25,000 pictures a month, "
            "and needs no payment card. Each picture you read is sent to OCR.space over the internet, which is slower "
            "than reading on this computer, and pictures over about 1 MB are made smaller first."
        ),
        engine=online_translators.OCR_SPACE,
        steps=[
            (
                "Open OCR.space's page for a free key, type your email address and press Register. The key is sent to "
                "that address.",
                ("Open the free key page", OCR_SPACE_KEY_URL),
            ),
        ],
        usage_links=[("Open OCR.space", OCR_SPACE_URL)],
        test=_test_ocr(OCR_SPACE),
        ocr_engine=OCR_SPACE,
    ),
    OPENAI_VISION: _Service(
        title="Set Up OpenAI AI Vision",
        what="OpenAI AI Vision",
        intro=(
            "OpenAI's AI models can read the text in a picture. It uses the same key as OpenAI translation. This is an "
            "AI model: each picture you read is sent to OpenAI over the internet, which takes a few seconds, and every "
            "picture uses part of your credit (tokens). Reading often, like Auto Read does, adds up fast, so set a "
            "spending limit."
        ),
        engine=online_translators.OPENAI,
        steps=_OPENAI_STEPS,
        usage_links=_OPENAI_LINKS,
        test=_test_ocr(OPENAI_VISION),
        ocr_engine=OPENAI_VISION,
    ),
    GEMINI_VISION: _Service(
        title="Set Up Gemini AI Vision",
        what="Gemini AI Vision",
        intro=(
            "Gemini, Google's AI, can read the text in a picture. It uses the same key as Gemini translation. This is an "
            "AI model: each picture you read is sent to Google over the internet, which takes a few seconds. The free "
            "tier limits how much you can send each minute and day, and on it Google may use what you send to improve "
            "its products."
        ),
        engine=online_translators.GEMINI,
        steps=[
            (
                "Open Google AI Studio and sign in with a Google account. Press Create API key (pick or make a "
                "project if it asks), and copy the key.",
                ("Open AI Studio Keys", GEMINI_OCR_URL),
            ),
        ],
        usage_links=[("Open Usage", GEMINI_USAGE_URL), ("Open Google's Price List", GEMINI_PRICING_URL)],
        test=_test_ocr(GEMINI_VISION),
        ocr_engine=GEMINI_VISION,
    ),
    CLAUDE_VISION: _Service(
        title="Set Up Claude AI Vision",
        what="Claude AI Vision",
        intro=(
            "Claude, Anthropic's AI, can read the text in a picture. It uses the same key as Claude translation. This is "
            "an AI model: each picture you read is sent to Anthropic over the internet, which takes a few seconds, and "
            "every picture uses part of your credit (tokens). Reading often, like Auto Read does, adds up fast, so set "
            "a spending limit."
        ),
        engine=online_translators.CLAUDE,
        steps=[
            ("Open Anthropic's console and sign in, or make an account.", ("Open the Console", CLAUDE_URL)),
            ("Add some credit: Settings, Billing, then add a small amount like 5 dollars.", ("Open Billing", CLAUDE_BILLING_URL)),
            (
                "Set a limit so it can't cost more than you want (recommended): Settings, Limits, and set a monthly spend limit.",
                ("Open Limits", CLAUDE_LIMITS_URL),
            ),
            ("Make the key: Settings, API Keys, Create Key. Copy the key at once: it is shown only once.", ("Open the Keys page", CLAUDE_KEYS_URL)),
        ],
        usage_links=[("Open Usage and Cost", CLAUDE_USAGE_URL), ("Open Anthropic's Price List", CLAUDE_PRICING_URL)],
        test=_test_ocr(CLAUDE_VISION),
        ocr_engine=CLAUDE_VISION,
    ),
    OLLAMA_VISION: _Service(
        title="Set Up Ollama AI Vision",
        what="Ollama AI Vision",
        intro=(
            "Ollama can run an AI model on your own computer that looks at a picture and reads its text. Nothing goes over "
            "the internet and it costs nothing, but it needs a fairly strong computer, a few GB of space for the model, "
            "and each picture can take several seconds. It needs a model that can see pictures, which is a different "
            "one from the model it translates with."
        ),
        engine=online_translators.OLLAMA_VISION,
        steps=[
            ("Install Ollama and start it. It keeps running in the background.", ("Open the Ollama download", OLLAMA_DOWNLOAD_URL)),
            (
                "Get a model that can see: open Command Prompt and type  ollama pull qwen2.5vl:7b  and press Enter. That "
                "model is about 6 GB. A smaller one is minicpm-v, which is weaker.",
                ("See other models", OLLAMA_MODELS_URL),
            ),
        ],
        usage_links=[("Open Ollama's Models", OLLAMA_MODELS_URL)],
        test=_test_ocr(OLLAMA_VISION),
        ocr_engine=OLLAMA_VISION,
        key_label="model name",
        secret=False,
    ),
}


_SITE_NAMES = {
    "google.com": "Google",
    "openai.com": "OpenAI",
    "anthropic.com": "Anthropic",
    "azure.com": "Microsoft",
    "microsoft.com": "Microsoft",
    "deepl.com": "DeepL",
    "elevenlabs.io": "ElevenLabs",
    "ocr.space": "OCR.space",
}


def _site_name(url: str) -> str:
    """The company whose website an address belongs to ("https://console.cloud.google.com/" is "Google")."""
    host = (QUrl(url).host() or "").lower()
    for domain, name in _SITE_NAMES.items():
        if host == domain or host.endswith("." + domain):
            return name
    return host.removeprefix("www.") or "the service"


def page_label(label: str, url: str) -> str:
    """A button that opens a website says so. A billing button says whose website, since this program
    bills nobody: "Open Billing" becomes "Open Billing" and, on a second line, "on Google website".
    Anything else: "Open Usage" becomes "Open Usage Page"."""
    if "Billing" in label:
        return f"{label}\non {_site_name(url)} website"
    label = label.replace("download", "Download")
    return label[:-4] + "Page" if label.lower().endswith(" page") else label + " Page"


def _spoken(label: str) -> str:
    return label.replace("\n", " ")


class OnlineSetup(QWidget):
    """The setup of one online service, as a section of its panel on the Add-ons page: the steps, then
    the place for the key."""

    # The key was saved (or deleted).
    key_changed = Signal()
    # The test's answer (what the service said) and an error message ("" when it worked).
    _tested = Signal(str, str)

    def __init__(self, parent: QWidget, service: str = TRANSLATE) -> None:
        super().__init__(parent)
        self._service = SERVICES[service]
        # What this turns on beside the key: the voices of an online voice engine, or an engine that reads
        # pictures. None for a translator.
        self._feature = (
            online_voices.ENGINES[self._service.voice_engine]
            if self._service.voice_engine
            else online_ocr.Toggle(self._service.ocr_engine)
            if self._service.ocr_engine
            else None
        )
        self._engine = self._service.engine
        self._tested.connect(self._on_tested)

        layout = QVBoxLayout(self)
        layout.setContentsMargins(0, 0, 0, 0)
        layout.setSpacing(8)

        heading = QHBoxLayout()
        title = QLabel("Setup", self)
        self._title = title
        title.setStyleSheet("font-weight: bold; font-size: 14px;")
        heading.addWidget(title)
        line = QFrame(self)
        line.setFrameShape(QFrame.Shape.HLine)
        line.setStyleSheet("color: #b9c7d6;")
        heading.addWidget(line, 1)
        layout.addLayout(heading)

        body = self
        steps = layout
        # What only matters until the service is set up (see set_compact).
        self._setup_only: list[QWidget] = []
        intro = QLabel(self._service.intro, body)
        self._setup_only.append(intro)
        intro.setWordWrap(True)
        intro.setStyleSheet(SECONDARY_TEXT_STYLE)
        steps.addWidget(intro)
        for number, (text, link) in enumerate(self._service.steps, start=1):
            label = QLabel(f"{number}. {text}", body)
            label.setWordWrap(True)
            steps.addWidget(label)
            self._setup_only.append(label)
            if link is not None:
                text = page_label(link[0], link[1])
                button = QPushButton(text, body)
                button.setAccessibleName(_spoken(text))
                button.setAccessibleDescription("Opens the website in your browser")
                button.clicked.connect(lambda _checked=False, url=link[1]: QDesktopServices.openUrl(QUrl(url)))
                steps.addWidget(button, 0, Qt.AlignmentFlag.AlignLeft)
                self._setup_only.append(button)

        disclaimer = QLabel(DISCLAIMER, self)
        disclaimer.setTextFormat(Qt.TextFormat.RichText)
        disclaimer.setWordWrap(True)
        layout.addWidget(disclaimer)
        self._setup_only.append(disclaimer)
        label_text = self._service.key_label
        paste_row = QHBoxLayout()
        self._paste_label = QLabel(self)
        self._paste_text = (f"{len(self._service.steps) + 1}. Paste the {label_text} here:", f"Your {label_text}:")
        paste_row.addWidget(self._paste_label)
        if self._service.secret:
            where = (
                "Saved in Windows' secure storage (Credential Manager) on this computer, not in a plain file."
                if sys.platform == "win32"
                else "Saved in a file only you can read, in this app's data folder."
            )
            kept = QLabel(where, self)
            kept.setWordWrap(True)
            kept.setStyleSheet(SECONDARY_TEXT_STYLE)
            paste_row.addWidget(kept, 1)
        else:
            paste_row.addStretch()
        layout.addLayout(paste_row)
        key_row = QHBoxLayout()
        self._key_edit = QLineEdit(self)
        self._key_edit.setAccessibleName(label_text.capitalize())
        self._key_edit.setPlaceholderText(f"Paste the {label_text} here")
        if self._service.secret:
            # Shown as dots, like a password: the key is only for this app to use.
            self._key_edit.setEchoMode(QLineEdit.EchoMode.Password)
        self._key_edit.textChanged.connect(self._update_buttons)
        key_row.addWidget(self._key_edit, 1)
        self._test_button = QPushButton("Check Key" if self._service.secret else "Check", self)
        self._test_text = self._test_button.text()
        self._test_button.setAccessibleDescription("Ask the service to do something small with this, to see that it works")
        self._test_button.clicked.connect(self._on_test)
        key_row.addWidget(self._test_button)
        self._save_button = QPushButton("Save", self)
        self._save_button.setAccessibleDescription("Keep this on this computer" + (", in Windows' secure storage" if self._service.secret else ""))
        self._save_button.clicked.connect(self._on_save)
        key_row.addWidget(self._save_button)
        self._delete_button = QPushButton("Delete Key" if self._service.secret else "Delete", self)
        self._delete_button.setStyleSheet(DANGER_BUTTON_STYLE)
        self._delete_button.setAccessibleDescription("Remove what is saved from this computer")
        self._delete_button.clicked.connect(self._on_delete)
        key_row.addWidget(self._delete_button)
        layout.addLayout(key_row)
        # Microsoft's and Azure's keys also come with a region.
        self._region_edit = QLineEdit(self)
        self._region_edit.setAccessibleName("Region")
        self._region_edit.setPlaceholderText(self._service.extra_hint)
        self._region_edit.textChanged.connect(self._update_buttons)
        self._region_edit.setVisible(self._service.has_region)
        layout.addWidget(self._region_edit)
        self._status = QLabel("", self)
        self._status.setWordWrap(True)
        # What the service says can have web addresses in it: they are links.
        self._status.setTextFormat(Qt.TextFormat.RichText)
        self._status.setOpenExternalLinks(True)
        self._status.setTextInteractionFlags(Qt.TextInteractionFlag.TextBrowserInteraction)
        layout.addWidget(self._status)

        self.set_compact(False)
        self._update_buttons()

    def set_compact(self, compact: bool) -> None:
        """Once the service is set up, only the key is shown: the steps to get one are hidden."""
        for widget in self._setup_only:
            widget.setVisible(not compact)
        self._title.setText("Key" if compact else "Setup")
        self._paste_label.setText(self._paste_text[1 if compact else 0])

    def usage_links(self) -> list[tuple[str, str]]:
        """The service's own pages for what has really been used and what it costs: (button text, address)."""
        return list(self._service.usage_links)

    def usage_link_buttons(self, parent: QWidget) -> list[QPushButton]:
        """Buttons that open the service's own pages for what has really been used, and what it costs."""
        buttons = []
        for label, url in self._service.usage_links:
            text = page_label(label, url)
            button = QPushButton(text, parent)
            button.setAccessibleName(_spoken(text))
            button.setAccessibleDescription("Opens the website in your browser")
            button.clicked.connect(lambda _checked=False, url=url: QDesktopServices.openUrl(QUrl(url)))
            buttons.append(button)
        return buttons

    @property
    def _what(self) -> str:
        return self._service.what

    def _saved_key(self) -> str | None:
        return online_translators.key(self._engine)

    def _voices_off(self) -> bool:
        """Whether this sets up voices or picture reading, and it isn't turned on yet."""
        return self._feature is not None and not self._feature.is_installed()

    def focus_key(self) -> None:
        self._key_edit.setFocus()

    def show_saved(self) -> None:
        """Shows what is saved, when its panel is opened. The key is shown as dots, which can be changed
        by pasting another over it."""
        saved = self._saved_key()
        self._key_edit.setText(saved or "")
        self._region_edit.setText(online_translators.extra(self._engine))
        if saved:
            turn_on = f"Press Save or {self._test_text} to turn this on."
            self._show_status(
                f"This key is saved, and the other things from the same company use it too. {turn_on}"
                if self._voices_off() and self._engine in _SHARED_KEYS
                else turn_on
                if self._voices_off()
                else "This is saved. Paste another over it to change it."
            )
        else:
            self._show_status("")
        self._update_buttons()

    def confirm_leave(self) -> bool:
        """A key typed but not saved is asked about, so it isn't lost by closing the panel."""
        if not self._key_edit.text().strip() or not self._changed_from_saved():
            return True
        thing = self._service.key_label
        box = QMessageBox(
            QMessageBox.Icon.Warning,
            self._what,
            f"The {thing} is not saved yet.\nIf you close this, it is lost.",
            parent=self,
        )
        save = box.addButton("Save", QMessageBox.ButtonRole.AcceptRole)
        box.addButton("Close Without Saving", QMessageBox.ButtonRole.DestructiveRole)
        stay = box.addButton("Keep Editing", QMessageBox.ButtonRole.RejectRole)
        box.setDefaultButton(save)
        box.exec()
        clicked = box.clickedButton()
        if clicked is stay or clicked is None:
            return False
        if clicked is save:
            self._on_save()
            return not self._changed_from_saved()
        return True

    def _changed_from_saved(self) -> bool:
        text, region = self._key_edit.text().strip(), self._region_edit.text().strip()
        return text != self._saved_key() or (self._service.has_region and region != online_translators.extra(self._engine))

    def _update_buttons(self) -> None:
        text = self._key_edit.text().strip()
        self._test_button.setEnabled(bool(text) and self._test_button.text() == self._test_text)
        # For voices, saving what's already saved is what turns them on.
        self._save_button.setEnabled(bool(text) and (self._changed_from_saved() or self._voices_off()))
        self._delete_button.setVisible(self._saved_key() is not None)

    def _on_test(self) -> None:
        key, region = self._key_edit.text().strip(), self._region_edit.text().strip()
        self._test_button.setText("Checking...")
        self._test_button.setEnabled(False)
        self._show_status("Trying it...")

        def work() -> None:
            try:
                answer = self._service.test(key, region)
            except TranslationError as error:
                self._tested.emit("", str(error))
                return
            self._tested.emit(answer, "")

        threading.Thread(target=work, daemon=True).start()

    def _on_tested(self, answer: str, error: str) -> None:
        self._test_button.setText(self._test_text)
        self._update_buttons()
        thing = self._service.key_label
        if error:
            self._show_status(f"The {thing} didn't work. {error}", "bad")
            return
        # A key that works is kept and turned on right away: there is nothing more to decide.
        if self._changed_from_saved() or self._voices_off():
            if self._save():
                self._show_status(f"The {thing} works. {answer} Saved: {self._what} is ready.", "good")
        else:
            self._show_status(f"The {thing} works. {answer}", "good")

    def _on_save(self) -> None:
        if self._save():
            self._show_status(f"Saved. {self._what} is ready.", "good")

    def _save(self) -> bool:
        """Keeps the key (and region) and turns the service on. False, with the reason shown, when that isn't possible."""
        key = self._key_edit.text().strip()
        try:
            online_translators.set_key(self._engine, key)
            if self._service.has_region:
                online_translators.set_extra(self._engine, self._region_edit.text())
            if self._feature is not None:
                self._feature.enable()
        except OSError as error:
            self._show_status(f"Couldn't save it: {error}", "bad")
            return False
        self._update_buttons()
        self.key_changed.emit()
        return True

    def _on_delete(self) -> None:
        shared = " and everything else that uses the same key" if self._engine in _SHARED_KEYS else ""
        answer = QMessageBox.question(
            self,
            self._what,
            f"Delete it? It is removed from this computer, and {self._what}{shared} turn off. "
            "Your account with the service stays, so you can use it again.",
        )
        if answer != QMessageBox.StandardButton.Yes:
            return
        try:
            online_translators.remove_key(self._engine)
        except OSError as error:
            self._show_status(f"Couldn't delete it: {error}", "bad")
            return
        self._key_edit.clear()
        self._region_edit.clear()
        self._key_edit.setFocus()  # Delete is about to be hidden.
        self._show_status(f"Deleted. {self._what}{shared} turned off.")
        self._update_buttons()
        self.key_changed.emit()

    def _show_status(self, text: str, tone: str = "") -> None:
        """tone: "good" (green), "bad" (red) or "" (plain)."""
        self._status.setStyleSheet({"good": SUCCESS_TEXT_STYLE, "bad": ERROR_TEXT_STYLE}.get(tone, ""))
        self._status.setText(linkify(text))
        if text:
            QAccessible.updateAccessibility(QAccessibleAnnouncementEvent(self, text))
