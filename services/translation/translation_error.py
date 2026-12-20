"""The one kind of error every translator raises, so a translation that can't be done is told apart from a
bug. No Qt/UI code here."""


class TranslationError(Exception):
    """A translation couldn't be done; the message says why in plain words."""
