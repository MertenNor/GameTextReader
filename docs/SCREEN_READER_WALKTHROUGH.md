# Screen reader walkthrough

A step-by-step test of GameTextReader with a screen reader. The goal: find what a blind or low-vision person would not hear, or
would hear wrong. Start with NVDA (free). Narrator, which comes with Windows, is a good second check.

## 1. Get ready

**NVDA** (the main one this program is built for):
1. Download it from nvaccess.org (the "Download" button on the front page). It is free.
2. Install it, or choose "Run temporary copy" if you only want to try it. Both work.
3. NVDA starts talking. Turn the volume of your own program voice down so you can hear NVDA.
4. Useful keys. The NVDA key is Insert (or Caps Lock):
   - NVDA key + Q: quit NVDA.
   - NVDA key + N: the NVDA menu. Tools, then **Speech Viewer** shows everything NVDA says as text. Turn it on: it makes the
     walkthrough much easier, because you can read what was said.
   - Ctrl: stop it talking.
   - Tab and Shift+Tab: next and previous control. Arrow keys: inside lists and text.
   - NVDA key + Tab: says what has focus now.
   - NVDA key + Down arrow: reads from here on.

**Narrator** (built into Windows): Ctrl + Windows + Enter starts and stops it. The Narrator key is Caps Lock or Insert.
Caps Lock + F1 shows its commands.

Use the built program (the exe) for the final round, and the source for quick rounds.

Tip: close your own game or program first. The test is about GameTextReader.

## 2. How to test each window

For every window below, do three things:
1. **Tab through it.** Every control must be reached, in the order you see it. Nothing may be skipped, and focus must never jump to the
   left sidebar by itself.
2. **Listen.** Each control says what it is and what it does. An icon or a picture with no name is a bug.
3. **Use it with the keyboard only.** Everything that works with the mouse must work with the keys.

Write down every problem in the table at the end.

## 3. What to check, window by window

**First-start window** (it opens when the data folder is empty: set the environment variable `GAMETEXTREADER_DATA_DIR` to a new empty folder, then start the program)
- Each step is announced with its title ("Step 2 of 5: Updates").
- The tick boxes say what they are for. The icon choices read as a group. The preview is described.
- The hotkey button says "Hotkey for Stop Reading" and, after setting, says the keys in words.
- Back, Next and Finish are reachable.

**Sidebar (the tabs)**
- Each tab says its name and what it is for ("Read Areas, Areas you read").
- A tab with an update or a problem says so (the yellow and red dots).
- The blue dot (something is reading) is only for looking at, so NVDA may say nothing: that is as it should be.
- Changing tab with the arrows does not move you away by itself when you are in a window.

**Read Areas**
- The list of areas: each row says name, type, hotkey in words, voice.
- New Area and its menu. Setting a hotkey: the capture window explains what to do.
- The status line ("Reading...", "Translating...") is announced when it appears.
- "Layout saved" is announced after a save.

**Key caps and hotkeys everywhere**
- Hotkeys are drawn as pictures of keys, so this is the most likely trouble. NVDA must say them in words ("Control plus F1"),
  never "graphic" or nothing. Check: Read Areas rows, Automations tiles, All Hotkeys, Settings hotkeys, a layout's panel.

**Automations**
- Tiles: name, steps, repeat time, hotkey. The timer symbol has a hint ("repeats every 10 s").
- A running combo or a detection area that fires is shown as a pressed tile, so also check that NVDA says nothing odd.
- The "Running: Step 1 of 2" line under a combo's name is read when it changes.

**Text Rules, Voice Manager, Scan History**
- Lists and tables: each row says its parts. The voice list has numbers and columns: check they are read as rows.
- Download or Add Voices: the panel opens and the focus goes in. Closing it returns the focus.

**Add-ons**
- Each tile says its name, state ("Enabled", "Not set up", "Update available", "Not tested") and cost.
- Opening a tile opens its panel and moves the focus there.
- The "Works" and "Doesn't Work" buttons say which service they are for.

**Layout Browser**
- Each card says name, maker, installed, new, newer version. "Hide Installed Layouts" says what it does.
- The side panel (details): the play button for the description, the Download button, the version choice.
- Get Missing Add-ons: the list in its question window is read, and the progress is announced.

**My Layouts**
- Each row: name, tags, status, last used. The "..." button says "Info about <layout>". Right click toggles the details.
- Refresh, Open Layouts Folder, Check for Updates.
- The fit window: each way to fit is a choice with its description; "recommended" is heard.

**Settings**
- Search: typing narrows the list, and NVDA says how many settings were found.
- Each setting says what it does (its description is read after its name).
- The Updates section: each row says what it found. Check Now announces the result.

**Update window**
- The release notes are a text you can read line by line (arrow keys).
- The cards for add-ons, voices and layouts are each read. The buttons say what they do.

**Help & Info**
- Quick Start steps, the fixes with their numbered lists, and the links in them (they open that tab).
- The donation picture is read as "Buy me a coffee, one-time donation", and it can be pressed with Enter.

**Messages that appear by themselves**
- Banners (hotkeys on/off, monitoring started), "Layout saved", the offline notice, the error window. These must be said without
  moving focus.

## 4. Real reading

- Make a Quick Read Area and read some text on screen. NVDA and the program voice may talk at once: that is normal. Note how
  confusing it is, and whether the Stop hotkey is easy to find and use.
- **Voices while NVDA is running.** Read the same text with a Windows voice, a Piper voice and a Kokoro voice. For each one, note
  whether it is heard complete, cut off in the middle, or silent, and whether pressing keys in the program changes it. Then do the
  same with NVDA's own voice set to a different one. (A Windows voice and NVDA share Windows' speech system and can disturb each
  other; Piper and Kokoro play through the program's own audio. An older version had voices that stopped working with NVDA installed.)

## 5. Write down what you find

| Window | Control | What NVDA said (or did not say) | What it should say |
|---|---|---|---|
| | | | |

Send the table, and for each row the exact words from the Speech Viewer. Then each problem can be fixed one by one.
