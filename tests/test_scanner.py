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


def test_excludes_lock_hidden_and_prior_output(tmp_path: Path):
    for name in [
        "01_real.docx",
        "~$01_real.docx",   # Word lock file
        ".hidden.docx",     # hidden
        "합본_20260101_0900.docx",  # prior run output
    ]:
        (tmp_path / name).write_bytes(b"PK\x03\x04")
    output = tmp_path / "합본_new.docx"  # current target also excluded if present
    output.write_bytes(b"PK\x03\x04")

    result = scan(tmp_path, output)

    assert [p.name for p in result.docx_files] == ["01_real.docx"]


def test_doc_legacy_files_returned_separately(tmp_path: Path):
    (tmp_path / "01.docx").write_bytes(b"PK\x03\x04")
    (tmp_path / "02_legacy.doc").write_bytes(b"\xd0\xcf")  # OLE2 magic stub
    output = tmp_path / "out.docx"

    result = scan(tmp_path, output)

    assert [p.name for p in result.docx_files] == ["01.docx"]
    assert [p.name for p in result.skipped_doc_files] == ["02_legacy.doc"]
