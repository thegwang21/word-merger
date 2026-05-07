import os

import pytest


def _can_open_display() -> bool:
    """True if Tk can open a display: native on Windows/macOS, X11 on Linux."""
    if os.name == "nt":
        return True
    if os.uname().sysname == "Darwin":
        return True  # native Aqua, no DISPLAY required
    return bool(os.environ.get("DISPLAY"))


@pytest.mark.skipif(not _can_open_display(), reason="no display available")
def test_app_can_instantiate_and_destroy():
    from word_merger.gui import WordMergerApp

    app = WordMergerApp()
    app.update()
    app.destroy()
