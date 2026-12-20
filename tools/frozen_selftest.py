"""Checks that a built GameTextReader has everything it needs, by running the same code
inside a program built the same way (see tools/build_exe.py --selftest). It prints one
line per check, PASS or FAIL or SKIP, and exits with 1 if anything failed.

    frozen_selftest.exe                 everything, including installing the add-ons
                                        (a few hundred MB of downloads)
    frozen_selftest.exe --no-downloads  only what needs no internet

It can also run as plain Python (python tools/frozen_selftest.py), to compare.
Add-ons are installed into a temporary folder, never into the real one. No Qt/UI code
here beyond building the window.
"""
import glob
import os
import shutil
import sys
import tempfile
import time
import traceback

# No screen needed (and no window flashing up).
os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
if not getattr(sys, "frozen", False):
    sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

failed = 0


def check(name: str, work, skip_reason: str = "") -> None:
    """Runs one check and prints how it went. work() may return a few words to show."""
    global failed
    if skip_reason:
        print(f"SKIP  {name} ({skip_reason})", flush=True)
        return
    started = time.time()
    try:
        detail = work() or ""
    except Exception:  # noqa: BLE001 - a check must report any failure, whatever it is
        failed += 1
        print(f"FAIL  {name} ({time.time() - started:.1f}s)\n{traceback.format_exc()}", flush=True)
        return
    print(f"PASS  {name}{': ' + detail if detail else ''} ({time.time() - started:.1f}s)", flush=True)


def text_picture(text: str):
    from PIL import Image, ImageDraw, ImageFont

    image = Image.new("RGB", (640, 90), "white")
    font = ImageFont.truetype(os.path.join(os.environ.get("WINDIR", r"C:\Windows"), "Fonts", "segoeui.ttf"), 40)
    ImageDraw.Draw(image).text((12, 18), text, fill="black", font=font)
    return image


def main() -> int:
    downloads = "--no-downloads" not in sys.argv
    import constants
    from services.addons import addon_service

    # Before anything else starts, so the window never sees the real add-ons folder: this
    # installs into a temporary one, and nothing real is touched. The ones earlier runs
    # left behind (hundreds of MB each) are deleted first.
    for old in glob.glob(os.path.join(tempfile.gettempdir(), "selftest_addons_*")):
        shutil.rmtree(old, ignore_errors=True)
    addon_service.ADDONS_DIR = tempfile.mkdtemp(prefix="selftest_addons_")
    addon_service.activate_installed()

    def app_files():
        paths = [constants.APP_ICON_PATH, os.path.join(constants.APP_DIR, "LICENSE"), os.path.join(constants.APP_DIR, "NOTICE.md")]
        paths += [path for path, _, _ in constants.SUPPORT_LINKS]
        missing = [os.path.basename(path) for path in paths if not os.path.exists(path)]
        assert not missing, f"missing: {missing}"
        return f"{len(paths)} files, from {constants.APP_DIR}"

    check("the app's own files are found", app_files)

    from PySide6.QtWidgets import QApplication

    app = QApplication(sys.argv)

    def window():
        from ui.main_window import MainWindow

        main_window = MainWindow()
        main_window.show()
        for _ in range(10):
            app.processEvents()
        return f"{main_window.main_tab_list.count() + main_window.bottom_tab_list.count()} tabs"

    check("the window builds with all its tabs", window)

    from services.ocr import ocr_service
    from services.speech.tts_service import TtsService

    def logging_without_console():
        # The built program has no console, so no stdout or stderr: the logging has to start anyway.
        import logging_config

        saved = (sys.stdout, sys.stderr, sys.excepthook)
        folder = tempfile.mkdtemp(prefix="selftest_logs_")
        logging_config.APP_DOCUMENTS_DIR = folder
        logging_config.LOG_PATH = os.path.join(folder, "debug.log")
        logging_config.PREVIOUS_LOG_PATH = os.path.join(folder, "debug.previous.log")
        logging_config.CRASH_PATH = os.path.join(folder, "crash.log")
        try:
            sys.stdout = sys.stderr = None
            logging_config.setup_logging()
            print("this is dropped quietly")  # No console to print to.
        finally:
            sys.stdout, sys.stderr, sys.excepthook = saved
        assert os.path.exists(logging_config.LOG_PATH), "no log file"
        shutil.rmtree(folder, ignore_errors=True)
        return "started with no console"

    check("logging starts without a console", logging_without_console)

    def report():
        from services.system import system_report

        text = system_report.build(["Screen 1: 1920 by 1080, scaling 100% (main)"], 0)
        assert "Add-ons:" in text and "Data folder:" in text, text
        return f"{len(text.splitlines())} lines"

    check("the system report builds", report)

    check("Windows voices are found", lambda: f"{len(TtsService().system_voices())} voices")

    def newer_voices():
        from services.speech import windows_voices

        names = windows_voices.voice_names()
        if not names:
            return "this computer has no newer Windows voices"
        samples, rate = windows_voices.synthesize("Hello there.", names[0], 100)
        assert samples.size > 1000, samples.size
        return f"{len(names)} voices, {names[0]} spoke {samples.size / rate:.1f} s"

    check("Windows' newer voices speak", newer_voices)

    def windows_ocr():
        text = ocr_service.recognize_text(text_picture("Hello world"), ocr_service.WINDOWS_OCR)
        assert "hello" in text.lower(), repr(text)
        return repr(text)

    check("Windows OCR reads a picture", windows_ocr)

    reason = "" if downloads else "--no-downloads"

    def online_without_windows_certificates():
        # A fresh Windows has few trusted certificates yet, so this uses only the ones packed
        # with the app and nothing from this computer: it must still reach the sites the app needs.
        import ssl
        import urllib.request

        import certifi

        only_packed = ssl.create_default_context(cafile=certifi.where())
        reached = []
        for address in (
            "https://pypi.org/pypi/pip/json",
            "https://huggingface.co/api/models/onnx-community/Kokoro-82M-v1.0-ONNX",
            "https://github.com/OHF-Voice/piper1-gpl",
        ):
            with urllib.request.urlopen(address, timeout=30, context=only_packed) as response:
                assert response.status == 200, address
            reached.append(address.split("/")[2])
        from services.system import web

        with web.urlopen("https://pypi.org/pypi/pip/json", 30) as response:  # The app's own way.
            assert response.status == 200
        return "reached " + ", ".join(reached)

    check("the internet works with only the app's own certificates", online_without_windows_certificates, reason)

    def install(addon_id: str, which: int = 0) -> None:
        source = addon_service.source(addon_id)
        addon_service.install(source, addon_service.releases(source)[which], lambda _fraction: None, lambda: False)

    def rapid_ocr():
        install("rapidocr")
        text = ocr_service.recognize_text(text_picture("Hello world"), ocr_service.RAPID_OCR)
        assert "hello" in text.lower(), repr(text)
        import rapidocr

        return f"{text!r}, loaded from {os.path.dirname(rapidocr.__file__)}"

    check("the RapidOCR add-on installs and reads", rapid_ocr, reason)

    def piper():
        from services.speech import piper_service

        keys = piper_service.installed_keys()
        if not keys:
            return "no Piper voice downloaded here, so only the add-on was installed"
        install("piper")
        samples, rate = piper_service.synthesize("Hello there.", piper_service.VoiceSettings(keys[0]), 100)
        assert samples.size > 1000, samples.size
        return f"spoke {samples.size / rate:.1f} s with {keys[0]}"

    check("the Piper add-on installs and speaks", piper, reason)

    def kokoro():
        from services.speech import kokoro_service

        install("kokoro", 2)  # the smallest model
        voice = next(item for item in kokoro_service.catalog() if item.key == "af_sarah")
        kokoro_service.install_voice(voice, lambda _fraction: None, lambda: False)
        samples, rate = kokoro_service.synthesize("Hello there.", "af_sarah", 100)
        assert samples.size > 1000, samples.size
        import kokoro_onnx

        return f"spoke {samples.size / rate:.1f} s, library from {os.path.dirname(kokoro_onnx.__file__)}"

    check("the Kokoro add-on installs and speaks", kokoro, reason)

    def translator():
        from services.translation import translation_service

        install("argos")
        translation_service.FOLDER = os.path.join(addon_service.ADDONS_DIR, "..", "translation_selftest")
        pair = next(item for item in translation_service.pairs() if item.code == "translate-en_fr")  # the smallest
        translation_service.download(pair, lambda _fraction: None, lambda: False)
        text = translation_service.translate("Good morning, my friend.", "en", "fr")
        assert "bonjour" in text.lower(), repr(text)
        import ctranslate2

        shutil.rmtree(translation_service.FOLDER, ignore_errors=True)
        return f"{text!r}, library from {os.path.dirname(ctranslate2.__file__)}"

    check("the translator add-on installs and translates", translator, reason)

    def opus_translator():
        from services.translation import translation_service

        install("opusmt")
        translation_service.settings.engine = translation_service.ENGINE_OPUS
        translation_service.FOLDER = os.path.join(addon_service.ADDONS_DIR, "..", "translation_selftest")
        pair = next(item for item in translation_service.pairs() if item.code == "opus-en-fr")
        translation_service.download(pair, lambda _fraction: None, lambda: False)
        text = translation_service.translate("Good morning, my friend.", pair.from_code, pair.to_code)
        assert "bonjour" in text.lower(), repr(text)
        shutil.rmtree(translation_service.FOLDER, ignore_errors=True)
        return f"{pair.from_name} to {pair.to_name}: {text!r}"

    check("the Opus-MT add-on installs, makes a language file ready and translates", opus_translator, reason)
    # What can be deleted now is (the add-ons' loaded libraries stay locked until this ends).
    shutil.rmtree(addon_service.ADDONS_DIR, ignore_errors=True)
    print(f"\n{'ALL CHECKS PASSED' if not failed else str(failed) + ' CHECK(S) FAILED'}", flush=True)
    return 1 if failed else 0


if __name__ == "__main__":
    code = main()
    sys.stdout.flush()
    os._exit(code)  # Background threads (OCR, speech) shouldn't keep it open.
