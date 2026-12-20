"""The words of the Full Written Guide window and of Help & Info: sections of short paragraphs, written to be easy to read and
to be read out loud. No Qt/UI code here: the window asks for the sections, or for a search, and shows what it gets.

Write for someone who has never seen the app. Short sentences, the words that are on the screen (the names of buttons
and tabs exactly as they are shown), no technical words, and no symbols a voice would read out loud (no arrows).
Anything done in order is written as numbered steps: a paragraph that starts with a number and a full stop ("1. ..."),
after one line that says what the steps are for. The window shows those paragraphs as steps."""
import re
from dataclasses import dataclass

# A paragraph that is one step of a list of steps starts like this.
STEP_START = re.compile(r"^(\d+)\.\s")


@dataclass(frozen=True)
class Section:
    title: str
    paragraphs: tuple[str, ...]


# Things that can go wrong and what to do, as numbered steps: (the problem, the steps). Also shown on Help & Info.
PROBLEMS = (
    ("Nothing is read, or you hear the message No OCR Engine Selected.",
     ("Open [[show:ocr|Add-ons]].", "Press Enable on an OCR engine. One must be on for areas that read the screen.")),
    ("The picture of the screen is all black.",
     ("To see what the app saw, open [[show:debug|File, then Debug Console]], and look at Show Last Captured Image.",
      "Open [[show:fullscreen|Settings]].", "Under Areas and Capture, turn on Fullscreen Mode. It is for games that run in fullscreen.")),
    ("It says No text found.",
     ("Check that the box covers the text, with a little room around it.",
      "If it still finds nothing, open the area's details and try Image Processing, to make the text clearer.")),
    ("A hotkey does nothing.",
     ("The Master Hotkey may have turned all hotkeys off. Press it again.",
      "Check that no pop-up window is open, because hotkeys wait while one is.")),
    ("You hear no sound.",
     ("Check GameTextReader Volume in [[show:volume|Settings]].",
      "Check that the area has a voice in its details. [[show:voices|Voice Manager]] shows the voices you have.")),
    ("The wrong language is read, or the text is garbled.",
     ("Open [[show:ocr|Add-ons]] and open your OCR engine's panel.",
      "Pick the right language for the OCR engine.", "Download its language if it is missing.")),
)


def numbered(steps: tuple[str, ...]) -> tuple[str, ...]:
    """The steps of a fix with "1. ", "2. " in front, the way the guide writes steps."""
    return tuple(f"{number}. {step}" for number, step in enumerate(steps, 1))


SECTIONS = (
    Section("Getting Started", (
        "GameTextReader reads text from your screen out loud. You show it where the text is, it finds the text, and a voice reads it to you.",
        "To be shown where to click, one step at a time, open [[Help & Info|Help and Info]] and press Start Guide under Step-by-Step Guides.",
        "Here is how to read text from your screen for the first time.",
        "1. Open the [[Add-ons]] tab. Make sure an OCR engine is Enabled. OCR is the part that finds text in a picture of your screen. Windows OCR comes with Windows and is ready to use.",
        "2. Open the [[Read Areas]] tab, press New Area, and choose Quick Read Area.",
        "3. Press Click to set hotkey on the new area, then press the key you want to use.",
        "4. Go to your game or program and press that key. Then drag over the text you want.",
        "5. Let go of the mouse. The text is read out loud.",
        "To stop the voice, press the Stop Reading hotkey {hotkey:Stop Reading}. You set it in [[Settings]], under Global Hotkeys.",
        "When you are ready for more, read the [[section:Read Areas|Read Areas]] section. A Read Area keeps one box in the same place, so you only press its hotkey.",
        "Every part of the app has its own section here. Pick one on the left, or use the search box.",
    )),
    Section("Read Areas", (
        "A Read Area is a box you draw once. Every time you press its hotkey, the text in that same box is read. It is good for a place that always stays the same, like the text box of a game.",
        "To make a Read Area, follow these steps.",
        "1. Open the [[Read Areas]] tab, press New Area, and choose Read Area.",
        "2. A box appears in the middle of the screen, and the Area Editor opens. Drag the box over the text. Drag its edges to change its size.",
        "3. Press Done in the editor.",
        "4. Press Click to set hotkey on the new area, and press the key you want.",
        "5. Press that key whenever you want the text in the box read.",
        "To change an area, press it in the list. Its details open on the right. There you pick its voice, its read speed, and whether it translates.",
        "Press Manual Trigger in the details to read the area now, without its hotkey.",
        "Press Rename to give the area another name. Press Delete This Area to remove it.",
        "Press Read Area Editor to see all your boxes on the screen at once. Drag a box to move it, or drag its edges to change its size. Press Done when you are finished.",
        "In the editor, the tabs at the bottom left are pages. Press the plus to add a page. Use pages to keep the boxes of different games or screens apart.",
        "The Transparency slider in the editor makes the boxes easier to see through. Freeze Screen holds the picture still while you place the boxes.",
    )),
    Section("Quick Read Areas", (
        "A Quick Read Area has no box. Each time you press its hotkey, you drag a new spot on the screen, and the text there is read at once. It is good for things that move around, like a chat or a menu that opens in different places.",
        "To make a Quick Read Area, follow these steps.",
        "1. Open the [[Read Areas]] tab, press New Area, and choose Quick Read Area.",
        "2. Press Click to set hotkey on the new area, and press the key you want.",
        "3. Press that key anywhere. Then drag over the text you want, and let go of the mouse. The text is read.",
        "You can have several Quick Read Areas. Each one can have its own voice, speed and language.",
    )),
    Section("Clipboard and Selected Text", (
        "This kind of area reads text you selected, or text you copied. It takes no picture of the screen, so it needs no OCR.",
        "To use it, follow these steps.",
        "1. Open the [[Read Areas]] tab, press New Area, and choose Clipboard and Selected Text.",
        "2. Press Click to set hotkey on the new area, and press the key you want.",
        "3. In any program, select some text with the mouse or the keyboard.",
        "4. Press the key. The app copies the selected text for you, and reads it. What was on your clipboard before is put back.",
        "In the details of the area, under What it reads, the Reads list lets you choose Selected Text or Clipboard. Selected Text is the one above. Clipboard reads what you copied yourself, so copy the text first, then press the key.",
        "A program that runs as administrator does not accept the copy from this app. If Selected Text does nothing there, run GameTextReader as administrator too.",
    )),
    Section("Voices", (
        "Open [[Voice Manager]] to see and choose your voices. The list on the right is My Voices. Those are the voices you can pick for your areas.",
        "To get a new voice, follow these steps.",
        "1. In [[Voice Manager]], press Download or Add Voices.",
        "2. Find the voice you want. You can search, or pick a language. Press Download. For an online voice, press Add.",
        "3. Close that window. Pick the voice in the list on the left, and press Add to put it in My Voices.",
        "4. Open an area, and pick the voice in its details.",
        "Some voices work without the internet. Others, like Google or OpenAI voices, need an account and a key, which you set up in [[Add-ons]].",
        "Until you change it, every voice you have installed is in My Voices. To take one out of your lists of voices, pick it on the right and press Remove. It stays installed, and you can add it again.",
        "The up and down buttons beside My Voices change the order of the voices. Format chooses what is shown about each voice.",
        "Press the Listen button on a voice to hear it say a short sentence. You can change that sentence in Voice Preview.",
        "Press Voice Preview to type your own text and hear any voice read it.",
        "To make your own voice, follow these steps.",
        "1. Pick a voice in the list.",
        "2. Press Create Custom Voice.",
        "3. Change the sliders, and press Listen to hear how it sounds.",
        "4. Press Save Voice.",
        "If you remove a voice that a custom voice was made from, the custom voice is kept and shows greyed out. It works again when you download the first voice again.",
        "Use the search box under the voice tabs to find a voice by its name, language or type.",
    )),
    Section("Translating", (
        "GameTextReader can translate the text before it reads it. You need a translator first.",
        "To translate without the internet, follow these steps.",
        "1. Open the [[Add-ons]] tab, and then the Available tab.",
        "2. Press the Argos Translate tile, then press Install. It also installs the Translation Engine it runs on, and asks you first.",
        "3. When it is installed, open its tile again and press Enable.",
        "4. In the same panel, pick the languages, and download the language files you need.",
        "5. Open an area's details and tick Translate the text that is found in this area.",
        "Or turn on Always Translate in [[Settings]], under General. Then every area translates, and each area's own Translate box is ticked and greyed out.",
        "Opus-MT works the same way as Argos Translate. Only one translator is used at a time.",
        "Online translators, like Google Translate or DeepL, need an account and a key. Their panel shows you the steps. Some are free up to a limit, so check what they cost.",
    )),
    Section("Text Rules", (
        "Text Rules clean up the text before it is read. You find them in the [[Text Rules]] tab.",
        "Ignored Words is a list of words you type. They are left out of what is read.",
        "Chat and Repeated Text can leave out chat names, and text that was already read, so you do not hear the same thing again and again.",
        "Fix OCR Mistakes puts right letters and numbers that OCR often gets wrong, like a zero that is read as the letter O.",
        "Numbers and Units has settings for numbers and units, like how a unit is spoken.",
        "Text Replacement lets you write your own rules. Each rule changes one thing into another before it is read. Turn them all off with the Use Text Replacement box.",
    )),
    Section("Automations", (
        "Automations read things for you, without a hotkey. Open the [[Automations]] tab.",
        "A Detection Area watches a spot on the screen. When the screen looks like a picture you saved, it can start a Read Area or a combo. To make one, follow these steps.",
        "1. Open the [[Automations]] tab and press Add Detection Area.",
        "2. Press Set Detection Area, then drag over the spot to watch. What is there now becomes the picture it waits for.",
        "3. Next to Trigger, pick what should happen when the screen matches: a Read Area or a combo.",
        "4. Press Start Monitoring on the area.",
        "The Match slider says how much the screen must look like your picture. When the bar passes the handle, it triggers.",
        "Start Monitoring All Areas watches every detection area that is enabled.",
        "An Area Combo is a list of steps that run one after the other. To make one, follow these steps.",
        "1. Press Add Area Combo.",
        "2. Press Add Step, and choose Area or Timer.",
        "3. For an Area step, pick the area in its list. For a Timer step, type how long to wait, in milliseconds. 1000 is one second.",
        "4. Add more steps the same way. They run in the order you see them.",
        "5. Give the combo a hotkey, or tick Repeat every to run it every few seconds.",
        "Each card has a button to Enable or Disable it. A disabled detection area or combo is kept, but does nothing.",
    )),
    Section("Hotkeys", (
        "A hotkey is a key you press to make something happen, even while you are in a game. To set one, follow these steps.",
        "1. Press the hotkey button.",
        "2. Press the key, key combination, mouse button or controller button you want.",
        "3. Let go. The button now shows your hotkey.",
        "If a key is already used, the app tells you what uses it. You can take it over, keep it as it is, or pick another.",
        "Add Key lets one hotkey have a second key. Remove a Key takes single keys away. Unbind Hotkey takes the whole hotkey away.",
        "Right click any hotkey button for Set New Hotkey, Remove a Key and Unbind Hotkey.",
        "In [[Settings]], under Global Hotkeys, you set Stop Reading {hotkey:Stop Reading}, Pause and Resume {hotkey:Pause / Resume}, the Area Editor {hotkey:Area Editor}, and the Master Hotkey {hotkey:Master Hotkey}.",
        "The Master Hotkey turns all your other hotkeys off and on. It is useful when you want to type without anything being read.",
        "Press All Hotkeys in [[Settings]] to see every hotkey in one place, on the Global Hotkeys and Current Layout tabs, and change any of them. Undo and Redo take back a change.",
    )),
    Section("Add-ons", (
        "Add-ons are extra parts of the program: OCR engines, voices and translators. Open the [[Add-ons]] tab.",
        "To get an add-on, follow these steps.",
        "1. Open the Available tab.",
        "2. Press the tile of the add-on you want.",
        "3. Press Install. Some are big downloads, so the tile shows the size.",
        "4. For an OCR engine or a translator, press Enable to use it.",
        "The Installed tab shows what you have. A tile says Enabled or Disabled at the top right. Disable stops using it, and nothing is deleted.",
        "Online services need an account and a key. Their panel shows the steps. Many are free up to a limit. Set a spending limit on their website to be safe.",
        "Press Manage Add-ons to see what takes up room and delete what you do not need.",
        "To look for newer add-ons and voices, press Check Now in [[Settings]], under Updates.",
    )),
    Section("Scan History", (
        "Scan History keeps what was read, so you can read it again or look back.",
        "Press an entry to see it, and press Read Selected Scan to hear it again. The Repeat Latest Scan hotkey {hotkey:Repeat Latest Scan} reads the last one again from anywhere.",
        "Use the search box to find words. Separate words with commas, and each one is marked in a colour of its own.",
        "The history is deleted when you close the app, unless you save it with Save History.",
    )),
    Section("Settings", (
        "Settings has everything that is for the whole app. Use the search box at the top to find a setting.",
        "General: the program volume, what to say when no text is found, and Always Translate.",
        "Alerts on the Screen: the small bar that says Reading or Generating, banners, and where they show.",
        "Areas and Capture: Fullscreen Mode for games where the picture is black, and how areas are picked.",
        "Global Hotkeys: your main hotkeys, and the All Hotkeys list.",
        "Appearance: icons on the tabs.",
        "Ignore Screens: screens the app should leave alone.",
        "Updates: check for newer versions of the program, add-ons, voices and layouts.",
    )),
    Section("Layouts", (
        "A layout is everything you set up: your areas, rules and automations. You can have one for each game or program.",
        "To make and save a layout, follow these steps.",
        "1. Open [[My Layouts]] and press New Layout. Give it a name.",
        "2. Add your areas in [[Read Areas]].",
        "3. Open the File menu and press Save.",
        "To open a layout later, open [[My Layouts]] and press Open on it. The three dots beside it show more about it, and let you rename, copy or delete it.",
        "Save your layout often. The app asks if you forget when you close it.",
        "Open [[Layout Browser]] to find layouts that other people made. Pick one to see it, then press Download to My Layouts.",
    )),
    Section("If Something Doesn't Work", tuple(line for problem, steps in PROBLEMS for line in (problem, *numbered(steps))) + (
        "If it still does not work, open [[Help & Info|Help and Info]] and use Send Feedback or Report, under Feedback or Problem. It can include the debug log, so the answer comes quicker.",
    )),
)


# Markup inside a paragraph:
#   [[Settings]]                    a link that shows that tab of the main window
#   [[Help & Info|Help and Info]]   the same, with other words shown and spoken than the name of the tab
#   [[section:Read Areas|Read Areas]]   a link to a section of the Full Written Guide window itself
#   [[show:volume|Settings]]        shows a control of the main window and outlines it for a moment
#   {hotkey:Stop Reading}           the hotkey that is set for it now, or "not set yet" (the window fills it in)
LINK = re.compile(r"\[\[(?:(tab|section|show):)?([^\]|]+)(?:\|([^\]]+))?\]\]")
HOTKEY = re.compile(r"\{hotkey:([^}]+)\}")
_TOKEN = re.compile(r"(\[\[[^\]]+\]\]|\{hotkey:[^}]+\})")
NOT_SET = "not set yet"


@dataclass(frozen=True)
class Piece:
    kind: str  # "text", "tab", "section", "show" or "hotkey"
    text: str  # What is shown and spoken: the words, or the name of the hotkey.
    target: str = ""  # The tab or section a link goes to.


def pieces(paragraph: str) -> list[Piece]:
    """A paragraph cut into its words, its links and its hotkeys."""
    found = []
    for part in _TOKEN.split(paragraph):
        if not part:
            continue
        link, hotkey = LINK.fullmatch(part), HOTKEY.fullmatch(part)
        if link:
            kind = link.group(1) or "tab"
            found.append(Piece(kind, link.group(3) or link.group(2), link.group(2)))
        elif hotkey:
            found.append(Piece("hotkey", hotkey.group(1)))
        else:
            found.append(Piece("text", part))
    return found


def plain_text(paragraph: str, hotkey_now=None) -> str:
    """What a paragraph says, without the markup. hotkey_now(name) gives a hotkey's name as it is set now (None: not
    set); without it the hotkeys are left out, which is what a search looks through."""
    words = []
    for piece in pieces(paragraph):
        if piece.kind != "hotkey":
            words.append(piece.text)
        elif hotkey_now is not None:
            words.append(f"({hotkey_now(piece.text) or NOT_SET})")
    return "".join(words).replace("  ", " ").replace(" .", ".").replace(" ,", ",")


@dataclass(frozen=True)
class Match:
    section: int  # Index in SECTIONS.
    paragraphs: tuple[int, ...]  # The paragraphs of that section that match.


def words_of(query: str) -> list[str]:
    return [word for word in re.split(r"\s+", query.lower().strip()) if word]


def search(query: str) -> list[Match]:
    """The sections with a paragraph that has every word of the query in it (or the section's title does, then all of it)."""
    words = words_of(query)
    if not words:
        return []
    found = []
    for number, section in enumerate(SECTIONS):
        title = section.title.lower()
        if all(word in title for word in words):
            found.append(Match(number, tuple(range(len(section.paragraphs)))))
            continue
        hits = tuple(
            index for index, paragraph in enumerate(section.paragraphs) if all(word in plain_text(paragraph).lower() for word in words)
        )
        if hits:
            found.append(Match(number, hits))
    return found
