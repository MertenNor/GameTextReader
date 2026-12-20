# Project layout

| Folder or file | What it is |
|---|---|
| `main.py`, `constants.py`, `logging_config.py` | Where the program starts, its fixed settings, and its log. |
| `ui/` | Everything on screen: windows, pages, dialogs, widgets. No real work is done here. |
| `services/` | The real work, with no screen code: reading text from the screen, OCR, voices, hotkeys, layouts, add-ons, settings, translation. |
| `assets/` | Pictures and sounds the program uses. |
| `tools/` | The build: `build_exe.py` makes the exe, `check_dependencies.py` and `frozen_selftest.py` check it. |
| `build.ps1`, `requirements.txt` | Build the exe, and the libraries it needs. |
| `docs/` | This page, and how to test the program with a screen reader. |
| `private_config.example.py` | The settings for services you may run yourself (download counting, a feedback form). Copy it to `private_config.py` and fill it in; without it those parts are off. |
| `LICENSE`, `NOTICE.md` | The license and the libraries the program uses. |

The rule of the code: a button, a hotkey and an automation all call the same method of a service, and a service has no screen code in it.
