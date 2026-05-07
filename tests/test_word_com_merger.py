import sys
from pathlib import Path

import pytest


pytestmark = pytest.mark.skipif(
    sys.platform != "win32",
    reason="Word COM is only available on Windows",
)


def test_word_com_merger_merges_two_docs(sample_docs: list[Path], tmp_path: Path):
    pytest.importorskip("win32com.client")
    from word_merger.mergers.base import detect_word_available

    if not detect_word_available():
        pytest.skip("Word not installed")

    from word_merger.mergers.word_com import WordComMerger

    output = tmp_path / "merged.docx"
    result = WordComMerger().merge(sample_docs[:2], output)

    assert result.success is True
    assert output.exists()
