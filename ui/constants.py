"""Sizes and styles the pages share, so the same thing looks the same everywhere."""
TAB_COLUMN_WIDTH = 160

# A page that leads to an update opens as usual, waits this long, then glides down to it in this long (Settings to
# Updates, an add-on's panel to its "Update Available" line).
SCROLL_DELAY_MS = 250
SCROLL_GLIDE_MS = 400

# Background color for text that Text Replacement changed, wherever it's
# shown highlighted (the Text Replacement test box, Scan History).
REPLACED_HIGHLIGHT = "#fff2a8"

# Grey text under or next to a control that explains it, or shows a status
# (explanations under options, image captions, "Running: Step 2 of 3").
SECONDARY_TEXT_STYLE = "color: #555555;"

# The app's text colors for a problem, a warning and something that worked, so they look the same everywhere.
ERROR_COLOR = "#a12323"
WARNING_COLOR = "#7a4b00"
SUCCESS_COLOR = "#2e7d32"
# Updates are gold: the text ("Update Available", "N voices with an update") and the dot's yellow.
UPDATE_COLOR = "#b8860b"
UPDATE_DOT_COLOR = "#e0b400"
ERROR_TEXT_STYLE = f"color: {ERROR_COLOR};"
WARNING_TEXT_STYLE = f"color: {WARNING_COLOR};"
SUCCESS_TEXT_STYLE = f"color: {SUCCESS_COLOR}; font-weight: bold;"

# The shape of the small colored tags on the Add-ons tiles ("Local", "Free", "Not tested"); the colors are
# added by whoever uses it.
PILL_STYLE = "border-radius: 3px; padding: 0px 5px; font-size: 10px; font-weight: bold;"
# Translation is green: the tag of a layout that translates, and the button on Read Areas that says what is translated.
TRANSLATION_GREEN_BG = "#e3f4e8"
TRANSLATION_GREEN_TEXT = "#1b7a34"
TRANSLATION_GREEN_LINE = "#8fcaa0"

# Column headers for the app's lists (Scan History, Text Replacement): a grey
# bar with bold names and a clearly visible divider between columns, marking
# where to grab to resize (the native divider is a faint 1px line).
TABLE_HEADER_STYLE = (
    "QHeaderView::section { background-color: #ececec; font-weight: bold; padding: 4px 6px;"
    " border: none; border-right: 2px solid #8a8a8a; border-bottom: 1px solid #b5b5b5; }"
)

# Buttons that delete something for good (Remove Area, Delete All Rules, Uninstall, Delete Key): the size
# and look of an ordinary button, with a slightly red tint, so they look the same everywhere and stand out
# only a little. The grey, border and padding are those of an ordinary Windows button.
DANGER_BUTTON_STYLE = (
    "QPushButton { color: #3a0f0f; background-color: #f0d9d9; border: 1px solid #c9a3a3; border-radius: 0;"
    " padding: 3px 6px; }"
    "QPushButton:hover { background-color: #f7e4e4; border-color: #c0392b; }"
    "QPushButton:pressed { background-color: #ecc9c9; border-color: #a12323; }"
    "QPushButton:disabled { color: #8a8a8a; background-color: #ececec; border-color: #cfcfcf; }"
)

# The same for a button that starts something and turns into a red one that stops it (Start Monitoring).
START_BUTTON_STYLE = (
    "QPushButton { color: #0f2e12; background-color: #d9efdb; border: 1px solid #a3c9a6; border-radius: 0;"
    " padding: 3px 6px; }"
    "QPushButton:hover { background-color: #e4f5e6; border-color: #2e7d32; }"
    "QPushButton:pressed { background-color: #c9e6cc; border-color: #1f5d24; }"
    "QPushButton:disabled { color: #8a8a8a; background-color: #ececec; border-color: #cfcfcf; }"
)

# The two big buttons at the top of Read Areas and Automations: blue adds something, green opens an editor.
ADD_BUTTON_STYLE = (
    "QPushButton { background-color: #1a5fb4; color: #ffffff; font-weight: bold; padding: 5px 16px;"
    " border: 1px solid #1a5fb4; border-radius: 3px; }"
    "QPushButton:hover { background-color: #164f94; }"
    "QPushButton:focus { border: 2px solid #000000; }"
)
GREEN_BUTTON_STYLE = (
    "QPushButton { background-color: #2e7d32; color: #ffffff; font-weight: bold; padding: 5px 16px;"
    " border: 1px solid #2e7d32; border-radius: 3px; }"
    "QPushButton:hover { background-color: #256628; }"
    "QPushButton:focus { border: 2px solid #000000; }"
)
# Space between the top buttons and the list and settings under them, on both tabs.
TOP_BUTTONS_GAP = 12

# The box around the settings of a detection area or a combo on the Automations tab (white, with a rounded border).
# A box widget needs the object name CARD_NAME and the WA_StyledBackground attribute.
CARD_NAME = "card"
CARD_MARGINS = (10, 8, 10, 8)


def card_style() -> str:
    """The style for a card."""
    return f"#{CARD_NAME} {{ background-color: #ffffff; border: 1px solid #b9c7d6; border-radius: 6px; }}"


# The list of tiles on the left of the Read Areas and the Automations tabs is this wide, so the two tabs look the same.
TILE_LIST_WIDTH = 400
