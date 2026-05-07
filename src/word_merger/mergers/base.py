from __future__ import annotations

import sys
from dataclasses import dataclass, field
from pathlib import Path
from typing import Callable, Protocol


@dataclass
class MergeResult:
    success: bool
    output_path: Path
    pages_estimate: int | None = None
    warnings: list[str] = field(default_factory=list)
    error: str | None = None


ProgressCallback = Callable[[int, int], None]


class Merger(Protocol):
    name: str

    def merge(
        self,
        files: list[Path],
        output: Path,
        progress_cb: ProgressCallback | None = None,
    ) -> MergeResult: ...


def detect_word_available() -> bool:
    """True if the current process can dispatch Microsoft Word via COM."""
    if sys.platform != "win32":
        return False
    try:
        import win32com.client  # type: ignore[import-not-found]

        word = win32com.client.DispatchEx("Word.Application")
        word.Quit()
        return True
    except Exception:
        return False
