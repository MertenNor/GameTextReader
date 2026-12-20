"""The languages Google Translate offers, as this app names them. No Qt/UI code here.

Each is (this app's code, name, Google's code when it differs). The app's codes are the ones
the other translators use too, so a language chosen for one is the same language in another
(Norwegian is "nb" here, and "no" for Google).
"""
LANGUAGES: tuple[tuple[str, str, str], ...] = (
    ("af", "Afrikaans", "af"), ("sq", "Albanian", "sq"), ("am", "Amharic", "am"), ("ar", "Arabic", "ar"),
    ("hy", "Armenian", "hy"), ("as", "Assamese", "as"), ("ay", "Aymara", "ay"), ("az", "Azerbaijani", "az"),
    ("bm", "Bambara", "bm"), ("eu", "Basque", "eu"), ("be", "Belarusian", "be"), ("bn", "Bengali", "bn"),
    ("bho", "Bhojpuri", "bho"), ("bs", "Bosnian", "bs"), ("bg", "Bulgarian", "bg"), ("ca", "Catalan", "ca"),
    ("ceb", "Cebuano", "ceb"), ("zh", "Chinese", "zh-CN"), ("zt", "Chinese (traditional)", "zh-TW"),
    ("co", "Corsican", "co"), ("hr", "Croatian", "hr"), ("cs", "Czech", "cs"), ("da", "Danish", "da"),
    ("dv", "Dhivehi", "dv"), ("doi", "Dogri", "doi"), ("nl", "Dutch", "nl"), ("en", "English", "en"),
    ("eo", "Esperanto", "eo"), ("et", "Estonian", "et"), ("ee", "Ewe", "ee"), ("fi", "Finnish", "fi"),
    ("fr", "French", "fr"), ("fy", "Frisian", "fy"), ("gl", "Galician", "gl"), ("ka", "Georgian", "ka"),
    ("de", "German", "de"), ("el", "Greek", "el"), ("gn", "Guarani", "gn"), ("gu", "Gujarati", "gu"),
    ("ht", "Haitian Creole", "ht"), ("ha", "Hausa", "ha"), ("haw", "Hawaiian", "haw"), ("he", "Hebrew", "he"),
    ("hi", "Hindi", "hi"), ("hmn", "Hmong", "hmn"), ("hu", "Hungarian", "hu"), ("is", "Icelandic", "is"),
    ("ig", "Igbo", "ig"), ("ilo", "Ilocano", "ilo"), ("id", "Indonesian", "id"), ("ga", "Irish", "ga"),
    ("it", "Italian", "it"), ("ja", "Japanese", "ja"), ("jv", "Javanese", "jv"), ("kn", "Kannada", "kn"),
    ("kk", "Kazakh", "kk"), ("km", "Khmer", "km"), ("rw", "Kinyarwanda", "rw"), ("gom", "Konkani", "gom"),
    ("ko", "Korean", "ko"), ("kri", "Krio", "kri"), ("ku", "Kurdish", "ku"), ("ckb", "Kurdish (Sorani)", "ckb"),
    ("ky", "Kyrgyz", "ky"), ("lo", "Lao", "lo"), ("la", "Latin", "la"), ("lv", "Latvian", "lv"),
    ("ln", "Lingala", "ln"), ("lt", "Lithuanian", "lt"), ("lg", "Luganda", "lg"), ("lb", "Luxembourgish", "lb"),
    ("mk", "Macedonian", "mk"), ("mai", "Maithili", "mai"), ("mg", "Malagasy", "mg"), ("ms", "Malay", "ms"),
    ("ml", "Malayalam", "ml"), ("mt", "Maltese", "mt"), ("mi", "Maori", "mi"), ("mr", "Marathi", "mr"),
    ("lus", "Mizo", "lus"), ("mn", "Mongolian", "mn"), ("my", "Myanmar (Burmese)", "my"), ("ne", "Nepali", "ne"),
    ("nb", "Norwegian", "no"), ("ny", "Nyanja (Chichewa)", "ny"), ("or", "Odia", "or"), ("om", "Oromo", "om"),
    ("ps", "Pashto", "ps"), ("fa", "Persian", "fa"), ("pl", "Polish", "pl"), ("pt", "Portuguese", "pt"),
    ("pa", "Punjabi", "pa"), ("qu", "Quechua", "qu"), ("ro", "Romanian", "ro"), ("ru", "Russian", "ru"),
    ("sm", "Samoan", "sm"), ("sa", "Sanskrit", "sa"), ("gd", "Scots Gaelic", "gd"), ("nso", "Sepedi", "nso"),
    ("sr", "Serbian", "sr"), ("st", "Sesotho", "st"), ("sn", "Shona", "sn"), ("sd", "Sindhi", "sd"),
    ("si", "Sinhala", "si"), ("sk", "Slovak", "sk"), ("sl", "Slovenian", "sl"), ("so", "Somali", "so"),
    ("es", "Spanish", "es"), ("su", "Sundanese", "su"), ("sw", "Swahili", "sw"), ("sv", "Swedish", "sv"),
    ("tl", "Tagalog", "tl"), ("tg", "Tajik", "tg"), ("ta", "Tamil", "ta"), ("tt", "Tatar", "tt"),
    ("te", "Telugu", "te"), ("th", "Thai", "th"), ("ti", "Tigrinya", "ti"), ("ts", "Tsonga", "ts"),
    ("tr", "Turkish", "tr"), ("tk", "Turkmen", "tk"), ("ak", "Twi", "ak"), ("uk", "Ukrainian", "uk"),
    ("ur", "Urdu", "ur"), ("ug", "Uyghur", "ug"), ("uz", "Uzbek", "uz"), ("vi", "Vietnamese", "vi"),
    ("cy", "Welsh", "cy"), ("xh", "Xhosa", "xh"), ("yi", "Yiddish", "yi"), ("yo", "Yoruba", "yo"),
    ("zu", "Zulu", "zu"),
)

_GOOGLE_CODES = {code: google for code, _, google in LANGUAGES}


def google_code(code: str) -> str:
    """Google's code for one of this app's language codes."""
    return _GOOGLE_CODES.get(code, code)
