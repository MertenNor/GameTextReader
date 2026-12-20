"""The languages DeepL and Microsoft Translator offer, as this app names them: (this app's code, name,
the service's own code). No Qt/UI code here. This app's codes are the ones the other translators use
too, so a language chosen for one is the same language in another.
"""
from services.translation import google_languages

# DeepL's code is the one it takes for the language translated to; the language translated from is
# the part before any dash (EN-US is EN).
DEEPL: tuple[tuple[str, str, str], ...] = (
    ("ar", "Arabic", "AR"), ("bg", "Bulgarian", "BG"), ("cs", "Czech", "CS"), ("da", "Danish", "DA"),
    ("de", "German", "DE"), ("el", "Greek", "EL"), ("en", "English", "EN-US"), ("es", "Spanish", "ES"),
    ("et", "Estonian", "ET"), ("fi", "Finnish", "FI"), ("fr", "French", "FR"), ("hu", "Hungarian", "HU"),
    ("id", "Indonesian", "ID"), ("it", "Italian", "IT"), ("ja", "Japanese", "JA"), ("ko", "Korean", "KO"),
    ("lt", "Lithuanian", "LT"), ("lv", "Latvian", "LV"), ("nb", "Norwegian", "NB"), ("nl", "Dutch", "NL"),
    ("pl", "Polish", "PL"), ("pt", "Portuguese", "PT-PT"), ("pb", "Portuguese (Brazil)", "PT-BR"),
    ("ro", "Romanian", "RO"), ("ru", "Russian", "RU"), ("sk", "Slovak", "SK"), ("sl", "Slovenian", "SL"),
    ("sv", "Swedish", "SV"), ("tr", "Turkish", "TR"), ("uk", "Ukrainian", "UK"), ("zh", "Chinese", "ZH-HANS"),
    ("zt", "Chinese (traditional)", "ZH-HANT"),
)

# Microsoft's codes that differ from this app's; the rest are the same.
_MICROSOFT_CODES = {
    "tl": "fil", "pt": "pt-pt", "pb": "pt", "zh": "zh-Hans", "zt": "zh-Hant", "mn": "mn-Cyrl", "sr": "sr-Cyrl",
}
_MICROSOFT_SAME = (
    "af am ar as az ba bg bho bn bs ca cs cy da de doi dv el en es et eu fa fi fr ga gl gom gu ha he hi hr ht hu hy "
    "id ig is it ja ka kk km kn ko ky ln lo lt lv mai mg mi mk ml mr ms mt my nb ne nl nso or pa pl ps ro ru rw sd "
    "si sk sl sm sn so sq st sv sw ta te th ti tk tn tr tt ug uk ur uz vi xh yo yue zu"
).split()
_MORE_NAMES = {"pb": "Portuguese (Brazil)", "zt": "Chinese (traditional)", "yue": "Cantonese", "zh": "Chinese"}


def _name(code: str) -> str:
    return _MORE_NAMES.get(code) or next((name for known, name, _ in google_languages.LANGUAGES if known == code), code)


MICROSOFT: tuple[tuple[str, str, str], ...] = tuple(
    (code, _name(code), _MICROSOFT_CODES.get(code, code))
    for code in sorted({*_MICROSOFT_SAME, *_MICROSOFT_CODES}, key=_name)
)

_DEEPL_TARGET = {code: deepl for code, _, deepl in DEEPL}
_MICROSOFT_CODE = {code: microsoft for code, _, microsoft in MICROSOFT}


def deepl_target(code: str) -> str:
    return _DEEPL_TARGET.get(code, code.upper())


def deepl_source(code: str) -> str:
    return deepl_target(code).split("-")[0]


def microsoft_code(code: str) -> str:
    return _MICROSOFT_CODE.get(code, code)
