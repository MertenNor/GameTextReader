"""Starts the app: the loading picture first, then logging, the add-ons that are installed, and the main window."""
import sys

# Only what the loading picture needs is imported up here, so it can be on the screen as early as possible; the rest
# is loaded behind it (see main).
from PySide6.QtGui import QIcon
from PySide6.QtWidgets import QApplication

from constants import APP_ICON_PATH
from ui.loading_splash import LoadingSplash


def main() -> None:
    app = QApplication(sys.argv)
    app.setWindowIcon(QIcon(APP_ICON_PATH))
    splash = LoadingSplash()
    splash.show()
    splash.set_progress(3, "Starting")

    import logging

    import logging_config
    from logging_config import setup_logging
    from services.addons import addon_service
    from services.system import data_migration
    from ui import window_memory

    data_migration.fix_folder_name()  # Before the log: it opens a file in that folder.
    setup_logging()
    # --default-window: every window opens at its starting size and place, as for a new user, and nothing is remembered.
    window_memory.ignore_saved = "--default-window" in sys.argv
    splash.set_progress(8, "Looking for add-ons")
    # Before anything uses an add-on's libraries: finish deleting ones uninstalled
    # last time, and make the installed ones importable.
    data_migration.move_old_data_files()
    addon_service.finish_pending_removals()
    addon_service.activate_installed()
    # Files the previous version left in the data folder: asked about before anything reads or writes settings there.
    from ui.settings.previous_version_dialog import handle_previous_version

    from services.system import previous_version

    # The loading picture steps aside only when there is a question to ask (hiding it and showing it again made it flash).
    asking = previous_version.found()
    if asking:
        splash.hide()
    if not handle_previous_version():
        logging.info("Closed at the question about the previous version's files")
        return
    if asking:
        splash.show()
    splash.set_progress(15, "Loading the program")
    # The main window's code is only loaded now, behind the picture, which takes a few seconds.
    from ui.main_window import MainWindow

    splash.set_progress(25, "Building the window")
    window = MainWindow(splash.set_progress)
    from PySide6.QtCore import QTimer

    from ui import crash_report

    reporter = crash_report.install(window)  # An error nobody caught: logged, and a window offers to send a report.
    if window.first_start_pending():
        # The very first start: the welcome window is on the screen alone. The main window shows when it is closed (or when a button
        # in it needs a tab to look at), and until then the program must not end because no main window is open.
        app.setQuitOnLastWindowClosed(False)
        splash.close()
    else:
        window.show()
        splash.finish(window)
    if logging_config.last_run_crashed:
        QTimer.singleShot(1200, reporter.ask_about_last_run)  # Once the window is up.
    code = app.exec()
    addon_service.delete_waiting_folders_after_exit()
    logging.info("The program has ended")
    sys.exit(code)


if __name__ == "__main__":
    main()
