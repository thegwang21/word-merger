from pathlib import Path

from word_merger.logging_setup import setup_run_logger


def test_setup_run_logger_writes_to_named_file(tmp_path: Path):
    logger, log_path = setup_run_logger(tmp_path)
    logger.info("hello world")
    # Flush handlers
    for h in logger.handlers:
        h.flush()

    assert log_path.parent == tmp_path
    assert log_path.name.startswith("merge_log_")
    assert log_path.suffix == ".txt"
    assert "hello world" in log_path.read_text(encoding="utf-8")
