from pathlib import Path

from word_merger.mergers.base import MergeResult, detect_word_available


def test_merge_result_dataclass_minimal():
    r = MergeResult(success=True, output_path=Path("/tmp/out.docx"))
    assert r.success is True
    assert r.output_path == Path("/tmp/out.docx")
    assert r.warnings == []
    assert r.error is None
    assert r.pages_estimate is None


def test_detect_word_available_returns_false_off_windows():
    # On macOS / Linux, Word COM cannot be dispatched.
    assert detect_word_available() is False
