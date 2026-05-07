from pathlib import Path

from word_merger.scanner import scan


def test_natural_sort_orders_numeric_filenames(tmp_path: Path):
    # Create files in non-natural order
    for name in ["10.docx", "2.docx", "1.docx"]:
        (tmp_path / name).write_bytes(b"PK\x03\x04")  # minimal zip stub, scanner only checks extension
    output = tmp_path / "out.docx"

    result = scan(tmp_path, output)

    names = [p.name for p in result.docx_files]
    assert names == ["1.docx", "2.docx", "10.docx"]
