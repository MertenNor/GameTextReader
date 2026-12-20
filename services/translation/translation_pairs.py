"""One downloadable language file of a translator: a pair of languages (like English to
German). Shared by the pinned lists of each translator (argos_files, opus_files). No Qt/UI
code here.
"""
from dataclasses import dataclass


@dataclass(frozen=True)
class LanguagePair:
    engine: str  # The translator it is for (see translation_service.ENGINE_LABELS).
    code: str  # Unique among all pairs, e.g. "translate-en_de".
    from_code: str
    from_name: str
    to_code: str
    to_name: str
    file: str  # Where it is under the translator's download address.
    size: int
    md5: str
    marker: str = ""  # A model that writes several languages is told which one by this word, put in front of the text.
