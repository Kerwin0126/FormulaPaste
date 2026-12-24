"""Capture clean, real desktop screenshots of FormulaPaste for README documentation."""

from __future__ import annotations

import sys
from pathlib import Path

from PySide6.QtCore import QTimer
from PySide6.QtWidgets import QApplication

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

from src.core.models import TargetFormat
from src.ui.help_dialog import HelpDialog
from src.ui.main_window import MainWindow


def main() -> int:
    out_dir = ROOT / "docs" / "images"
    out_dir.mkdir(parents=True, exist_ok=True)

    app = QApplication(sys.argv)
    win = MainWindow()
    win.resize(1280, 780)
    win.show()

    steps = [
        ("overview-light.png", lambda: (win._apply_theme(dark=False), win._target_buttons[TargetFormat.WORD].click())),
        ("overview-dark.png", lambda: (win._apply_theme(dark=True), win._target_buttons[TargetFormat.WORD].click())),
        ("ppt-preview.png", lambda: (win._apply_theme(dark=False), win._target_buttons[TargetFormat.PPT].click())),
        ("excel-preview.png", lambda: (win._apply_theme(dark=False), win._target_buttons[TargetFormat.EXCEL].click())),
    ]

    idx = {"i": 0}

    def run_next() -> None:
        i = idx["i"]
        if i < len(steps):
            fname, action = steps[i]
            action()
            # Give QWebEngineView time to paint the MathML/HTML before grabbing
            QTimer.singleShot(900, lambda f=fname: capture_main(f))
        else:
            capture_help()

    def capture_main(fname: str) -> None:
        pix = win.grab()
        pix.save(str(out_dir / fname), "PNG")
        print(f"[CAPTURED] {fname} ({pix.width()}x{pix.height()})")
        idx["i"] += 1
        QTimer.singleShot(150, run_next)

    def capture_help() -> None:
        win._apply_theme(dark=False)
        dlg = HelpDialog(win, dark=False)
        dlg.show()

        def grab_dlg() -> None:
            pix = dlg.grab()
            pix.save(str(out_dir / "help-dialog.png"), "PNG")
            print(f"[CAPTURED] help-dialog.png ({pix.width()}x{pix.height()})")
            dlg.close()
            win.close()
            app.quit()

        QTimer.singleShot(400, grab_dlg)

    QTimer.singleShot(1000, run_next)
    return app.exec()


if __name__ == "__main__":
    raise SystemExit(main())
