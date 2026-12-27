# GameTextReader

Show GameTextReader where the text is on your screen, and a voice reads it to you. It works in any game or program, on any part
of your screen.

It was made for people who cannot easily read the screen.

![The Read Areas tab of GameTextReader](assets/screenshot_read_areas.png)

## It can finds the text for you

With a **Find Text Area** you don't have to select anything. Press one hotkey, and every text on the screen gets a box with a
number. Then choose what to hear:

- **Hold the mouse pointer on a box** for a moment. No click is needed, so it also suits eye trackers and head mice that move the
  mouse pointer.
- **Press its number**, or 0 to hear them all.
- **Click it.**

You decide how long to hold the pointer, how short a text can be, and whether to look at the whole screen or only a part of it.

<img width="60%" alt="Three texts on the screen, each with a colored box and a number" src="https://github.com/user-attachments/assets/5c811aa9-292e-4c9c-9721-cc182667dc2d" />

## What it does

- **Read Areas:** pick a part of the screen, press a hotkey, and the text in it is read aloud. A **Quick Read Area** lets you drag
  a new spot every time, and a **Find Text Area** finds the text by itself.
- **Floating Player:** a small bar on top of the screen with Back, Pause, Forward, Stop and speed. The buttons can be made up to
  three times as big, which makes them easier to hit with an eye tracker.
- **Hotkeys:** keyboard keys, mouse buttons or controller buttons.
- **Reading the screen (OCR):** Windows OCR, Tesseract, RapidOCR, or an online service with your own key.
- **Voices:** Windows voices, Piper, Kokoro, or online voices with your own key.
- **Translation:** the text can be translated before it is read, offline or with an online service.
- **Automations:** read several areas in order, or read when something shows up on screen.
- **Layouts:** save your whole setup and share it. The Layout Browser has layouts made by other people.

Extra OCR engines, voices and translators are downloaded from inside the program, when you want them.

## Get it

Download `GameTextReader.exe` from the [Releases](../../releases) page and run it. There is nothing to install.

Windows may show "Windows protected your PC" the first time, because the program is not signed. Press **More info**, then
**Run anyway**.

When a new version is out, the program can download and install it after asking you.

## Screen readers and keyboard

The program can be used with the keyboard: F6 moves between the areas of the window, and Ctrl+Tab between tabs. The keys are
listed on the **My Layouts** tab and in **Settings**, behind **No Mouse? Use These Keys**. Screen reader support is a work in progress, and reports are
welcome.

## Run it from the source

You need Windows and Python 3.12.

```
pip install -r requirements.txt
python main.py
```

To build the exe yourself: `.\build.ps1` (it makes its own build environment the first time).

## Help

- In the program, **Help & Info** has a Quick Start, fixes for common problems, and **Feedback or Problem**.
- Found a bug or want a feature? Open an [issue](../../issues).
- How the code is organised: [docs/PROJECT_LAYOUT.md](docs/PROJECT_LAYOUT.md).
- Testing with a screen reader: [docs/SCREEN_READER_WALKTHROUGH.md](docs/SCREEN_READER_WALKTHROUGH.md).

## Privacy

- The program reads only the part of the screen you choose. A Find Text Area looks at the whole screen, unless you pick a part. It
  looks when you press a hotkey, or when an automation you made is on.
- Your text and pictures stay on your computer, unless you set up an online service with your own key.
- A report is sent only when you send it yourself.
- The released program sends an anonymous count when you download a shared layout, update the program or install an add-on: a
  random ID made on your computer, with no name, screen or text. You can turn this off on first start or in Settings.
- Update checks, downloads and the Layout Browser contact GitHub or the download's own site.

## How it was made

GameTextReader is developed by Morten Gangsø, **using Claude Code**, Anthropic's AI coding assistant. Claude Code wrote much of
the code, working step by step with the developer, who decided what the program should do and tested it. This version is a full
rewrite of the older 0.9.x program.

## Support

GameTextReader is free. If it helps you, you can [buy me a coffee](https://buymeacoffee.com/mertennor).

## License

See [LICENSE](LICENSE). The libraries the program uses are listed in [NOTICE.md](NOTICE.md).
