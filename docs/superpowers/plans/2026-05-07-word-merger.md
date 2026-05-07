# Word Merger Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Build a Windows GUI utility that merges all `.docx` files in a chosen folder (natural-sorted by filename) into one .docx, with a blank page between each adjacent pair, while preserving each source's headers, footers, and page numbers.

**Architecture:** Tkinter GUI → Pipeline orchestrator → Merger interface with two implementations (`WordComMerger` via pywin32 for highest fidelity, `DocxComposeMerger` via docxcompose for Word-less fallback). Engine is auto-detected at runtime; user can override.

**Tech Stack:** Python 3.9+ (with `from __future__ import annotations` for 3.10-style union types), Tkinter (stdlib), python-docx, docxcompose, natsort, pywin32 (Windows extra), pytest, PyInstaller (build).

---

## File Structure

```
word-merger/
├── pyproject.toml                   # build config, deps
├── .gitignore
├── build_exe.ps1                    # PyInstaller build (Windows)
├── README.md
├── docs/superpowers/specs/2026-05-07-word-merger-design.md  (already exists)
├── src/word_merger/
│   ├── __init__.py
│   ├── __main__.py                  # entry point: launches GUI
│   ├── gui.py                       # Tkinter window
│   ├── pipeline.py                  # orchestrator: scan → merge
│   ├── scanner.py                   # FileScanner: list & sort
│   ├── logging_setup.py             # per-run log file
│   └── mergers/
│       ├── __init__.py
│       ├── base.py                  # Merger protocol, MergeResult, detect
│       ├── docx_compose.py          # DocxComposeMerger
│       └── word_com.py              # WordComMerger (Windows-only)
└── tests/
    ├── __init__.py
    ├── conftest.py                  # generates fixture .docx files
    ├── test_scanner.py
    ├── test_merger_base.py
    ├── test_docx_compose_merger.py
    ├── test_logging_setup.py
    ├── test_pipeline.py
    ├── test_gui.py
    └── test_word_com_merger.py      # auto-skipped off Windows
```

---

## Task 1: Project skeleton & dependencies

**Files:**
- Create: `pyproject.toml`
- Create: `.gitignore`
- Create: `src/word_merger/__init__.py`
- Create: `src/word_merger/mergers/__init__.py`
- Create: `tests/__init__.py`

- [ ] **Step 1: Create source/test directories**

```bash
mkdir -p src/word_merger/mergers tests/fixtures
touch src/word_merger/__init__.py src/word_merger/mergers/__init__.py tests/__init__.py
```

- [ ] **Step 2: Write `pyproject.toml`**

```toml
[build-system]
requires = ["setuptools>=68", "wheel"]
build-backend = "setuptools.build_meta"

[project]
name = "word-merger"
version = "0.1.0"
description = "Merge .docx files in a folder into a single document with blank pages between"
requires-python = ">=3.9"
dependencies = [
    "python-docx>=1.1.0",
    "docxcompose>=1.4.0",
    "natsort>=8.4.0",
]

[project.optional-dependencies]
windows = ["pywin32>=306"]
dev = [
    "pytest>=7.4",
    "pytest-mock>=3.12",
    "pyinstaller>=6.0",
]

[project.gui-scripts]
word-merger = "word_merger.__main__:main"

[tool.setuptools.packages.find]
where = ["src"]

[tool.pytest.ini_options]
testpaths = ["tests"]
```

- [ ] **Step 3: Write `.gitignore`**

```
__pycache__/
*.py[cod]
*.egg-info/
.pytest_cache/
build/
dist/
.venv/
venv/
*.spec
```

- [ ] **Step 4: Create virtualenv and install in editable mode (with dev extras)**

```bash
python3 -m venv .venv
source .venv/bin/activate
pip install -e ".[dev]"
```

Expected: install succeeds. `pywin32` is NOT installed (it's in `windows` extra, deliberately skipped on macOS).

- [ ] **Step 5: Verify pytest discovers no tests yet (sanity check)**

Run: `pytest`
Expected: `no tests ran` (exit code 5).

- [ ] **Step 6: Commit**

```bash
git add pyproject.toml .gitignore src/ tests/
git commit -m "chore: scaffold project structure and dependencies"
```

---

## Task 2: Test fixture builder

Generate sample `.docx` files at test time via `python-docx`. We don't commit binary fixtures.

**Files:**
- Create: `tests/conftest.py`

- [ ] **Step 1: Write conftest with `sample_docs` fixture**

```python
# tests/conftest.py
from pathlib import Path

import pytest
from docx import Document


def _make_doc(path: Path, header_text: str, body_text: str) -> None:
    doc = Document()
    section = doc.sections[0]
    section.header.paragraphs[0].text = header_text
    doc.add_paragraph(body_text)
    doc.save(path)


@pytest.fixture
def sample_docs(tmp_path: Path) -> list[Path]:
    """Three sample .docx files with distinct headers and bodies."""
    samples = [
        ("01_intro.docx",   "INTRO HEADER",   "Introduction body content."),
        ("02_main.docx",    "MAIN HEADER",    "Main chapter body content."),
        ("10_appendix.docx", "APPENDIX HEADER", "Appendix body content."),
    ]
    paths = []
    for name, header, body in samples:
        p = tmp_path / name
        _make_doc(p, header, body)
        paths.append(p)
    return paths


@pytest.fixture
def sample_folder(tmp_path: Path, sample_docs: list[Path]) -> Path:
    """tmp_path containing the three sample .docx files."""
    return tmp_path
```

- [ ] **Step 2: Smoke test**

Run: `pytest --collect-only`
Expected: `no tests ran` (still no tests, just verifying conftest imports cleanly).

- [ ] **Step 3: Commit**

```bash
git add tests/conftest.py
git commit -m "test: add fixture builder for sample .docx files"
```

---

## Task 3: FileScanner — natural sort

**Files:**
- Create: `src/word_merger/scanner.py`
- Create: `tests/test_scanner.py`

- [ ] **Step 1: Write failing test for natural sort**

```python
# tests/test_scanner.py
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
```

- [ ] **Step 2: Run, verify failure**

Run: `pytest tests/test_scanner.py -v`
Expected: FAIL — `ModuleNotFoundError: No module named 'word_merger.scanner'`.

- [ ] **Step 3: Implement scanner**

```python
# src/word_merger/scanner.py
from dataclasses import dataclass, field
from pathlib import Path

from natsort import natsorted


@dataclass
class ScanResult:
    docx_files: list[Path] = field(default_factory=list)
    skipped_doc_files: list[Path] = field(default_factory=list)
    skipped_other: list[Path] = field(default_factory=list)


def scan(folder: Path, output_path: Path) -> ScanResult:
    result = ScanResult()
    docx = []
    for entry in folder.iterdir():
        if not entry.is_file():
            continue
        if entry.suffix.lower() == ".docx":
            docx.append(entry)
    result.docx_files = [Path(p) for p in natsorted(docx, key=lambda p: p.name)]
    return result
```

- [ ] **Step 4: Run, verify pass**

Run: `pytest tests/test_scanner.py -v`
Expected: PASS.

- [ ] **Step 5: Commit**

```bash
git add src/word_merger/scanner.py tests/test_scanner.py
git commit -m "feat(scanner): list .docx files in natural sort order"
```

---

## Task 4: FileScanner — filtering rules

Add filtering for: Word lock files (`~$*.docx`), hidden files, the output file itself, prior-run outputs (`합본_*.docx`), and `.doc` legacy files (returned in a separate list).

**Files:**
- Modify: `src/word_merger/scanner.py`
- Modify: `tests/test_scanner.py`

- [ ] **Step 1: Add failing tests**

Append to `tests/test_scanner.py`:

```python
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
```

- [ ] **Step 2: Run, verify both fail**

Run: `pytest tests/test_scanner.py -v`
Expected: 1 PASS (existing) + 2 FAIL.

- [ ] **Step 3: Update scanner with filtering**

Replace `scan()` body:

```python
# src/word_merger/scanner.py
import fnmatch
from dataclasses import dataclass, field
from pathlib import Path

from natsort import natsorted


@dataclass
class ScanResult:
    docx_files: list[Path] = field(default_factory=list)
    skipped_doc_files: list[Path] = field(default_factory=list)
    skipped_other: list[Path] = field(default_factory=list)


_EXCLUDE_GLOBS = ["~$*", ".*", "합본_*.docx"]


def _is_excluded(name: str) -> bool:
    return any(fnmatch.fnmatch(name, g) for g in _EXCLUDE_GLOBS)


def scan(folder: Path, output_path: Path) -> ScanResult:
    result = ScanResult()
    docx = []
    output_resolved = output_path.resolve()
    for entry in folder.iterdir():
        if not entry.is_file():
            continue
        if entry.resolve() == output_resolved:
            continue
        if _is_excluded(entry.name):
            continue
        suffix = entry.suffix.lower()
        if suffix == ".docx":
            docx.append(entry)
        elif suffix == ".doc":
            result.skipped_doc_files.append(entry)
        else:
            result.skipped_other.append(entry)
    result.docx_files = [Path(p) for p in natsorted(docx, key=lambda p: p.name)]
    result.skipped_doc_files = [
        Path(p) for p in natsorted(result.skipped_doc_files, key=lambda p: p.name)
    ]
    return result
```

- [ ] **Step 4: Run, all tests pass**

Run: `pytest tests/test_scanner.py -v`
Expected: 3 PASS.

- [ ] **Step 5: Commit**

```bash
git add src/word_merger/scanner.py tests/test_scanner.py
git commit -m "feat(scanner): exclude lock/hidden/prior-output files; separate .doc legacy"
```

---

## Task 5: Merger base interface and engine detection

**Files:**
- Create: `src/word_merger/mergers/base.py`
- Create: `tests/test_merger_base.py`

- [ ] **Step 1: Write failing tests**

```python
# tests/test_merger_base.py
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
```

- [ ] **Step 2: Run, verify failure**

Run: `pytest tests/test_merger_base.py -v`
Expected: FAIL — `ModuleNotFoundError: word_merger.mergers.base`.

- [ ] **Step 3: Implement base module**

```python
# src/word_merger/mergers/base.py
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
```

- [ ] **Step 4: Run, verify pass**

Run: `pytest tests/test_merger_base.py -v`
Expected: 2 PASS.

- [ ] **Step 5: Commit**

```bash
git add src/word_merger/mergers/base.py tests/test_merger_base.py
git commit -m "feat(merger): add Merger protocol, MergeResult, and Word detection"
```

---

## Task 6: DocxComposeMerger — basic concatenation

Implement and test merging two documents into one (no blank page yet — added in Task 7).

**Files:**
- Create: `src/word_merger/mergers/docx_compose.py`
- Create: `tests/test_docx_compose_merger.py`

- [ ] **Step 1: Write failing test**

```python
# tests/test_docx_compose_merger.py
from pathlib import Path

from docx import Document

from word_merger.mergers.docx_compose import DocxComposeMerger


def test_merge_two_docs_contains_both_bodies(sample_docs: list[Path], tmp_path: Path):
    files = sample_docs[:2]
    output = tmp_path / "merged.docx"

    result = DocxComposeMerger().merge(files, output)

    assert result.success is True
    assert output.exists()
    text = "\n".join(p.text for p in Document(output).paragraphs)
    assert "Introduction body content." in text
    assert "Main chapter body content." in text
```

- [ ] **Step 2: Run, verify failure**

Run: `pytest tests/test_docx_compose_merger.py -v`
Expected: FAIL — `ModuleNotFoundError`.

- [ ] **Step 3: Implement merger (basic concat, no blank page)**

```python
# src/word_merger/mergers/docx_compose.py
from __future__ import annotations

from pathlib import Path

from docx import Document
from docxcompose.composer import Composer

from word_merger.mergers.base import MergeResult, ProgressCallback


class DocxComposeMerger:
    name = "docxcompose"

    def merge(
        self,
        files: list[Path],
        output: Path,
        progress_cb: ProgressCallback | None = None,
    ) -> MergeResult:
        if not files:
            return MergeResult(
                success=False, output_path=output, error="no input files"
            )
        total = len(files)
        master = Document(str(files[0]))
        composer = Composer(master)
        if progress_cb:
            progress_cb(1, total)
        for i, f in enumerate(files[1:], start=2):
            composer.append(Document(str(f)))
            if progress_cb:
                progress_cb(i, total)
        master.save(str(output))
        return MergeResult(success=True, output_path=output)
```

- [ ] **Step 4: Run, verify pass**

Run: `pytest tests/test_docx_compose_merger.py -v`
Expected: PASS.

- [ ] **Step 5: Commit**

```bash
git add src/word_merger/mergers/docx_compose.py tests/test_docx_compose_merger.py
git commit -m "feat(merger): docxcompose basic concatenation"
```

---

## Task 7: DocxComposeMerger — blank page between documents

Insert a page break before each subsequent document so a blank page sits between adjacent inputs.

**Files:**
- Modify: `src/word_merger/mergers/docx_compose.py`
- Modify: `tests/test_docx_compose_merger.py`

- [ ] **Step 1: Add failing test for page-break count**

Append to `tests/test_docx_compose_merger.py`:

```python
def test_blank_page_break_count_equals_n_minus_one(sample_docs: list[Path], tmp_path: Path):
    files = sample_docs  # 3 files
    output = tmp_path / "merged.docx"

    DocxComposeMerger().merge(files, output)

    # Count <w:br w:type="page"/> elements introduced by the merger.
    # Each blank-page insertion adds exactly one page break in a paragraph the merger creates.
    import zipfile
    with zipfile.ZipFile(output) as z:
        body_xml = z.read("word/document.xml").decode("utf-8")
    page_breaks = body_xml.count('w:type="page"')
    # Some source docs may already contain page breaks; the merger must add exactly N-1 more.
    # Sample fixtures contain none, so count == N - 1 == 2.
    assert page_breaks == len(files) - 1
```

- [ ] **Step 2: Run, verify failure**

Run: `pytest tests/test_docx_compose_merger.py -v`
Expected: 1 PASS (basic merge) + 1 FAIL (count is 0, expected 2).

- [ ] **Step 3: Update merger to insert page break before each subsequent doc**

Replace the loop in `merge()`:

```python
# src/word_merger/mergers/docx_compose.py (updated merge())
    def merge(
        self,
        files: list[Path],
        output: Path,
        progress_cb: ProgressCallback | None = None,
    ) -> MergeResult:
        if not files:
            return MergeResult(
                success=False, output_path=output, error="no input files"
            )
        total = len(files)
        master = Document(str(files[0]))
        composer = Composer(master)
        if progress_cb:
            progress_cb(1, total)
        for i, f in enumerate(files[1:], start=2):
            self._add_page_break(master)
            composer.append(Document(str(f)))
            if progress_cb:
                progress_cb(i, total)
        master.save(str(output))
        return MergeResult(success=True, output_path=output)

    @staticmethod
    def _add_page_break(doc) -> None:
        from docx.enum.text import WD_BREAK
        para = doc.add_paragraph()
        run = para.add_run()
        run.add_break(WD_BREAK.PAGE)
```

- [ ] **Step 4: Run, verify pass**

Run: `pytest tests/test_docx_compose_merger.py -v`
Expected: 2 PASS.

- [ ] **Step 5: Commit**

```bash
git add src/word_merger/mergers/docx_compose.py tests/test_docx_compose_merger.py
git commit -m "feat(merger): insert blank page between adjacent documents"
```

---

## Task 8: DocxComposeMerger — header preservation verified

`docxcompose` preserves source headers per appended section. Verify this holds with a test (no production code change expected).

**Files:**
- Modify: `tests/test_docx_compose_merger.py`

- [ ] **Step 1: Add test**

Append:

```python
def test_each_source_header_appears_in_output(sample_docs: list[Path], tmp_path: Path):
    output = tmp_path / "merged.docx"
    DocxComposeMerger().merge(sample_docs, output)

    merged = Document(output)
    all_header_text = " ".join(
        p.text
        for section in merged.sections
        for p in section.header.paragraphs
    )
    for expected in ("INTRO HEADER", "MAIN HEADER", "APPENDIX HEADER"):
        assert expected in all_header_text, f"missing header: {expected!r}"
```

- [ ] **Step 2: Run**

Run: `pytest tests/test_docx_compose_merger.py -v`
Expected: 3 PASS. If this fails, `docxcompose` is not preserving headers in this version — add a warning to the merger and document as a known limitation. (Resolve before continuing.)

- [ ] **Step 3: Commit**

```bash
git add tests/test_docx_compose_merger.py
git commit -m "test(merger): verify per-source header preservation"
```

---

## Task 9: DocxComposeMerger — corrupt input handling

**Files:**
- Modify: `src/word_merger/mergers/docx_compose.py`
- Modify: `tests/test_docx_compose_merger.py`

- [ ] **Step 1: Add failing test**

Append:

```python
def test_corrupt_input_returns_failure_with_error_message(tmp_path: Path):
    bad = tmp_path / "broken.docx"
    bad.write_bytes(b"not a real zip")
    good = tmp_path / "good.docx"
    Document().save(good)
    output = tmp_path / "merged.docx"

    result = DocxComposeMerger().merge([good, bad], output)

    assert result.success is False
    assert result.error is not None
    assert "broken.docx" in result.error
```

- [ ] **Step 2: Run, verify failure** (raises uncaught exception currently)

- [ ] **Step 3: Wrap loop in try/except**

Update `merge()` to catch per-file errors:

```python
        try:
            master = Document(str(files[0]))
        except Exception as e:
            return MergeResult(
                success=False, output_path=output,
                error=f"failed to open {files[0].name}: {e}",
            )
        composer = Composer(master)
        if progress_cb:
            progress_cb(1, total)
        for i, f in enumerate(files[1:], start=2):
            try:
                self._add_page_break(master)
                composer.append(Document(str(f)))
            except Exception as e:
                return MergeResult(
                    success=False, output_path=output,
                    error=f"failed to merge {f.name}: {e}",
                )
            if progress_cb:
                progress_cb(i, total)
        try:
            master.save(str(output))
        except Exception as e:
            return MergeResult(
                success=False, output_path=output,
                error=f"failed to save output: {e}",
            )
        return MergeResult(success=True, output_path=output)
```

- [ ] **Step 4: Run, verify pass**

Run: `pytest tests/test_docx_compose_merger.py -v`
Expected: 4 PASS.

- [ ] **Step 5: Commit**

```bash
git add src/word_merger/mergers/docx_compose.py tests/test_docx_compose_merger.py
git commit -m "feat(merger): return clean failure on corrupt inputs"
```

---

## Task 10: Per-run logging setup

Each merge run writes a log file alongside the output: `merge_log_YYYYMMDD_HHMM.txt`.

**Files:**
- Create: `src/word_merger/logging_setup.py`
- Create: `tests/test_logging_setup.py`

- [ ] **Step 1: Write failing test**

```python
# tests/test_logging_setup.py
from pathlib import Path
import logging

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
```

- [ ] **Step 2: Run, verify failure**

- [ ] **Step 3: Implement**

```python
# src/word_merger/logging_setup.py
from __future__ import annotations

import logging
from datetime import datetime
from pathlib import Path


def setup_run_logger(directory: Path) -> tuple[logging.Logger, Path]:
    directory.mkdir(parents=True, exist_ok=True)
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    log_path = directory / f"merge_log_{stamp}.txt"
    logger = logging.getLogger(f"word_merger.run.{stamp}")
    logger.setLevel(logging.INFO)
    logger.handlers.clear()
    handler = logging.FileHandler(log_path, encoding="utf-8")
    handler.setFormatter(logging.Formatter("%(asctime)s [%(levelname)s] %(message)s"))
    logger.addHandler(handler)
    logger.propagate = False
    return logger, log_path
```

- [ ] **Step 4: Run, verify pass**

Run: `pytest tests/test_logging_setup.py -v`
Expected: PASS.

- [ ] **Step 5: Commit**

```bash
git add src/word_merger/logging_setup.py tests/test_logging_setup.py
git commit -m "feat: per-run log file with timestamped name"
```

---

## Task 11: Pipeline — empty/single-file handling

**Files:**
- Create: `src/word_merger/pipeline.py`
- Create: `tests/test_pipeline.py`

- [ ] **Step 1: Write failing tests**

```python
# tests/test_pipeline.py
from pathlib import Path

from docx import Document

from word_merger.pipeline import run


def test_empty_folder_returns_failure(tmp_path: Path):
    result = run(tmp_path, tmp_path / "out.docx", engine="docxcompose")
    assert result.success is False
    assert result.error and "no .docx" in result.error.lower()


def test_single_file_is_copied_as_output(tmp_path: Path):
    src = tmp_path / "only.docx"
    Document().add_paragraph("only doc").save(src)
    output = tmp_path / "out.docx"

    result = run(tmp_path, output, engine="docxcompose")

    assert result.success is True
    assert output.exists()
    text = "\n".join(p.text for p in Document(output).paragraphs)
    assert "only doc" in text
```

- [ ] **Step 2: Run, verify failure**

- [ ] **Step 3: Implement pipeline scaffolding**

```python
# src/word_merger/pipeline.py
from __future__ import annotations

import shutil
from pathlib import Path
from typing import Callable, Literal

from word_merger.mergers.base import MergeResult, ProgressCallback, detect_word_available
from word_merger.mergers.docx_compose import DocxComposeMerger
from word_merger.scanner import scan

Engine = Literal["auto", "word", "docxcompose"]


def _select_merger(engine: Engine):
    if engine == "docxcompose":
        return DocxComposeMerger()
    if engine == "word":
        from word_merger.mergers.word_com import WordComMerger
        return WordComMerger()
    if detect_word_available():
        from word_merger.mergers.word_com import WordComMerger
        return WordComMerger()
    return DocxComposeMerger()


def run(
    folder: Path,
    output: Path,
    engine: Engine = "auto",
    progress_cb: ProgressCallback | None = None,
) -> MergeResult:
    scan_result = scan(folder, output)
    if not scan_result.docx_files:
        return MergeResult(
            success=False, output_path=output,
            error="no .docx files found in folder",
        )
    if len(scan_result.docx_files) == 1:
        shutil.copyfile(scan_result.docx_files[0], output)
        return MergeResult(
            success=True, output_path=output,
            warnings=["only one input file; output is a copy with no blank page"],
        )
    merger = _select_merger(engine)
    return merger.merge(scan_result.docx_files, output, progress_cb)
```

- [ ] **Step 4: Run, verify pass**

Run: `pytest tests/test_pipeline.py -v`
Expected: 2 PASS.

- [ ] **Step 5: Commit**

```bash
git add src/word_merger/pipeline.py tests/test_pipeline.py
git commit -m "feat(pipeline): scan and orchestrate merge; handle 0/1 file cases"
```

---

## Task 12: Pipeline — Word COM fallback

When the user requests `auto` and Word is available but throws during merge, fall back to docxcompose once.

**Files:**
- Modify: `src/word_merger/pipeline.py`
- Modify: `tests/test_pipeline.py`

- [ ] **Step 1: Add failing test using a fake "Word" merger that always fails**

Append to `tests/test_pipeline.py`:

```python
def test_word_failure_falls_back_to_docxcompose(sample_docs: list[Path], tmp_path: Path, monkeypatch):
    output = tmp_path / "merged.docx"

    class ExplodingMerger:
        name = "word"
        def merge(self, files, out, progress_cb=None):
            raise RuntimeError("simulated COM crash")

    # Force pipeline to pick the exploding "word" merger first.
    from word_merger import pipeline as pipeline_mod
    monkeypatch.setattr(pipeline_mod, "detect_word_available", lambda: True)
    monkeypatch.setattr(
        pipeline_mod,
        "_select_merger",
        lambda engine: ExplodingMerger() if engine in ("auto", "word") else pipeline_mod.DocxComposeMerger(),
    )

    result = pipeline_mod.run(tmp_path, output, engine="auto")

    assert result.success is True
    assert any("fallback" in w.lower() for w in result.warnings)
    assert output.exists()
```

- [ ] **Step 2: Run, verify failure**

- [ ] **Step 3: Add fallback logic to `run()`**

Replace the final two lines of `run()` with:

```python
    merger = _select_merger(engine)
    try:
        result = merger.merge(scan_result.docx_files, output, progress_cb)
    except Exception as e:
        if engine in ("auto", "word") and merger.name != "docxcompose":
            fallback = DocxComposeMerger()
            result = fallback.merge(scan_result.docx_files, output, progress_cb)
            result.warnings.append(
                f"primary engine {merger.name!r} crashed ({e}); fallback to docxcompose succeeded"
                if result.success
                else f"primary engine {merger.name!r} crashed ({e}); fallback also failed"
            )
        else:
            result = MergeResult(
                success=False, output_path=output, error=f"{merger.name} crashed: {e}",
            )
    return result
```

- [ ] **Step 4: Run, verify pass**

Run: `pytest tests/test_pipeline.py -v`
Expected: 3 PASS.

- [ ] **Step 5: Commit**

```bash
git add src/word_merger/pipeline.py tests/test_pipeline.py
git commit -m "feat(pipeline): fall back to docxcompose when Word COM crashes"
```

---

## Task 13: WordComMerger (Windows-only stub with skip-aware test)

This adapter must be implemented and integration-tested on a Windows machine with Word installed. The macOS leg of CI just verifies the import path and skip behavior.

**Files:**
- Create: `src/word_merger/mergers/word_com.py`
- Create: `tests/test_word_com_merger.py`

- [ ] **Step 1: Write skip-aware test**

```python
# tests/test_word_com_merger.py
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
```

- [ ] **Step 2: Implement WordComMerger**

```python
# src/word_merger/mergers/word_com.py
from __future__ import annotations

from pathlib import Path

from word_merger.mergers.base import MergeResult, ProgressCallback


# Word constants (avoid runtime constant generation issues with EnsureDispatch)
WD_PAGE_BREAK = 7
WD_FORMAT_XML_DOCUMENT = 12
WD_ALERTS_NONE = 0
WD_STORY = 6  # for Selection.EndKey unit


class WordComMerger:
    name = "word"

    def merge(
        self,
        files: list[Path],
        output: Path,
        progress_cb: ProgressCallback | None = None,
    ) -> MergeResult:
        import win32com.client  # type: ignore[import-not-found]

        word = win32com.client.DispatchEx("Word.Application")
        word.Visible = False
        word.DisplayAlerts = WD_ALERTS_NONE
        try:
            doc = word.Documents.Open(str(files[0].resolve()))
            if progress_cb:
                progress_cb(1, len(files))
            selection = word.Selection
            for i, f in enumerate(files[1:], start=2):
                selection.EndKey(Unit=WD_STORY)
                selection.InsertBreak(Type=WD_PAGE_BREAK)
                selection.InsertFile(
                    FileName=str(f.resolve()),
                    ConfirmConversions=False,
                )
                if progress_cb:
                    progress_cb(i, len(files))
            doc.SaveAs2(str(output.resolve()), FileFormat=WD_FORMAT_XML_DOCUMENT)
            doc.Close(SaveChanges=False)
            return MergeResult(success=True, output_path=output)
        finally:
            word.Quit()
```

- [ ] **Step 3: Run on macOS**

Run: `pytest tests/test_word_com_merger.py -v`
Expected: 1 SKIPPED ("Word COM is only available on Windows").

- [ ] **Step 4: Commit**

```bash
git add src/word_merger/mergers/word_com.py tests/test_word_com_merger.py
git commit -m "feat(merger): add Word COM adapter (Windows-only)"
```

> **Windows verification (deferred):** On a Windows machine with Word installed, run `pytest tests/test_word_com_merger.py -v` — should PASS. If it fails, debug there before building .exe.

---

## Task 14: GUI — minimal window scaffold

Build the Tkinter window with widgets only; behavior wired in Tasks 15–16.

**Files:**
- Create: `src/word_merger/gui.py`
- Create: `tests/test_gui.py`

- [ ] **Step 1: Write smoke test**

```python
# tests/test_gui.py
import os
import pytest


def _has_display() -> bool:
    if os.name == "nt":
        return True  # Windows always has a display in normal use
    return bool(os.environ.get("DISPLAY"))


@pytest.mark.skipif(not _has_display(), reason="no display available")
def test_app_can_instantiate_and_destroy():
    from word_merger.gui import WordMergerApp
    app = WordMergerApp()
    app.update()
    app.destroy()
```

- [ ] **Step 2: Implement GUI scaffold**

```python
# src/word_merger/gui.py
from __future__ import annotations

import tkinter as tk
from tkinter import ttk


class WordMergerApp(tk.Tk):
    def __init__(self) -> None:
        super().__init__()
        self.title("Word 합본 도구")
        self.geometry("520x320")
        self._build_widgets()

    def _build_widgets(self) -> None:
        pad = {"padx": 8, "pady": 4}

        ttk.Label(self, text="입력 폴더:").grid(row=0, column=0, sticky="e", **pad)
        self.folder_var = tk.StringVar()
        ttk.Entry(self, textvariable=self.folder_var, width=50).grid(row=0, column=1, **pad)
        ttk.Button(self, text="찾아보기").grid(row=0, column=2, **pad)

        ttk.Label(self, text="출력 파일:").grid(row=1, column=0, sticky="e", **pad)
        self.output_var = tk.StringVar()
        ttk.Entry(self, textvariable=self.output_var, width=50).grid(row=1, column=1, **pad)
        ttk.Button(self, text="찾아보기").grid(row=1, column=2, **pad)

        ttk.Label(self, text="엔진:").grid(row=2, column=0, sticky="e", **pad)
        self.engine_var = tk.StringVar(value="auto")
        engines = ttk.Frame(self)
        engines.grid(row=2, column=1, sticky="w", **pad)
        for value, label in [("auto", "자동"), ("word", "Word COM"), ("docxcompose", "docxcompose")]:
            ttk.Radiobutton(engines, text=label, value=value, variable=self.engine_var).pack(side="left", padx=4)

        self.preview = tk.Text(self, height=6, width=60, state="disabled")
        self.preview.grid(row=3, column=0, columnspan=3, **pad)

        self.progress = ttk.Progressbar(self, mode="determinate")
        self.progress.grid(row=4, column=0, columnspan=3, sticky="ew", **pad)

        self.status_var = tk.StringVar(value="준비")
        ttk.Label(self, textvariable=self.status_var).grid(row=5, column=0, columnspan=2, sticky="w", **pad)
        ttk.Button(self, text="합치기 실행").grid(row=5, column=2, sticky="e", **pad)


def main() -> None:
    WordMergerApp().mainloop()
```

- [ ] **Step 3: Run smoke test**

Run: `pytest tests/test_gui.py -v`
Expected: PASS (if `DISPLAY` is set on Linux/Mac) or SKIPPED.

- [ ] **Step 4: Commit**

```bash
git add src/word_merger/gui.py tests/test_gui.py
git commit -m "feat(gui): add Tkinter window scaffold"
```

---

## Task 15: GUI — wire folder browse and preview

**Files:**
- Modify: `src/word_merger/gui.py`

- [ ] **Step 1: Add imports at top of `gui.py`**

Insert these imports after the existing `tkinter`/`ttk` imports:

```python
from datetime import datetime
from pathlib import Path
from tkinter import filedialog

from word_merger.scanner import scan
```

- [ ] **Step 2: Add four methods to `WordMergerApp`**

Append these methods inside the class (after `_build_widgets`):

```python
    def on_browse_folder(self) -> None:
        folder = filedialog.askdirectory(title="입력 폴더 선택")
        if not folder:
            return
        self.folder_var.set(folder)
        self._set_default_output(Path(folder))
        self._refresh_preview()

    def on_browse_output(self) -> None:
        path = filedialog.asksaveasfilename(
            title="출력 파일 선택",
            defaultextension=".docx",
            filetypes=[("Word document", "*.docx")],
        )
        if path:
            self.output_var.set(path)
            self._refresh_preview()

    def _set_default_output(self, folder: Path) -> None:
        if not self.output_var.get():
            stamp = datetime.now().strftime("%Y%m%d_%H%M")
            self.output_var.set(str(folder / f"합본_{stamp}.docx"))

    def _refresh_preview(self) -> None:
        folder = self.folder_var.get()
        out = self.output_var.get()
        if not folder:
            return
        result = scan(Path(folder), Path(out) if out else Path(folder) / "out.docx")
        lines = [f"{i + 1:>2}. {p.name}" for i, p in enumerate(result.docx_files[:10])]
        if len(result.docx_files) > 10:
            lines.append(f"... 외 {len(result.docx_files) - 10}개")
        if result.skipped_doc_files:
            lines.append("")
            lines.append("[건너뜀 .doc 파일]")
            for p in result.skipped_doc_files:
                lines.append(f"  - {p.name}")
        self.preview.configure(state="normal")
        self.preview.delete("1.0", "end")
        self.preview.insert("1.0", "\n".join(lines))
        self.preview.configure(state="disabled")
```

- [ ] **Step 3: Wire the two browse buttons in `_build_widgets`**

Edit `_build_widgets` — find the row-0 browse button line:

```python
        ttk.Button(self, text="찾아보기").grid(row=0, column=2, **pad)
```

Replace with:

```python
        ttk.Button(self, text="찾아보기", command=self.on_browse_folder).grid(row=0, column=2, **pad)
```

Find the row-1 browse button line:

```python
        ttk.Button(self, text="찾아보기").grid(row=1, column=2, **pad)
```

Replace with:

```python
        ttk.Button(self, text="찾아보기", command=self.on_browse_output).grid(row=1, column=2, **pad)
```

- [ ] **Step 4: Manual smoke test on macOS**

Run: `python -m word_merger`
- Click "찾아보기" beside "입력 폴더" → pick a folder containing the sample test fixtures (or any folder with `.docx`).
- Confirm preview shows files in natural order, output filename auto-fills.

(No automated test — Tkinter file dialogs don't run headless cleanly.)

- [ ] **Step 5: Commit**

```bash
git add src/word_merger/gui.py
git commit -m "feat(gui): folder/output browse with live scan preview"
```

---

## Task 16: GUI — execute merge in worker thread

**Files:**
- Modify: `src/word_merger/gui.py`

- [ ] **Step 1: Add execute handler with threading**

Add at top of `gui.py`:

```python
import os
import threading
from tkinter import messagebox

from word_merger.pipeline import run as pipeline_run
```

Add methods to `WordMergerApp`:

```python
    def on_execute(self) -> None:
        folder = self.folder_var.get().strip()
        output = self.output_var.get().strip()
        if not folder or not output:
            messagebox.showerror("입력 필요", "입력 폴더와 출력 파일을 모두 지정하세요.")
            return
        self.status_var.set("실행 중...")
        self.progress.configure(value=0)
        thread = threading.Thread(
            target=self._run_pipeline,
            args=(Path(folder), Path(output), self.engine_var.get()),
            daemon=True,
        )
        thread.start()

    def _run_pipeline(self, folder: Path, output: Path, engine: str) -> None:
        def progress(current: int, total: int) -> None:
            pct = int(current / total * 100)
            self.after(0, lambda: self.progress.configure(value=pct))

        try:
            result = pipeline_run(folder, output, engine=engine, progress_cb=progress)  # type: ignore[arg-type]
        except Exception as e:
            self.after(0, lambda: self._on_done_error(str(e)))
            return
        self.after(0, lambda: self._on_done(result))

    def _on_done(self, result) -> None:
        self.progress.configure(value=100 if result.success else 0)
        if result.success:
            warnings = "\n".join(result.warnings) or "경고 없음"
            self.status_var.set("완료")
            if messagebox.askyesno(
                "성공",
                f"합본 완료:\n{result.output_path}\n\n경고:\n{warnings}\n\n폴더 열기?",
            ):
                self._open_folder(result.output_path.parent)
        else:
            self.status_var.set("실패")
            messagebox.showerror("실패", result.error or "알 수 없는 오류")

    def _on_done_error(self, msg: str) -> None:
        self.status_var.set("오류")
        messagebox.showerror("오류", msg)

    @staticmethod
    def _open_folder(folder: Path) -> None:
        if os.name == "nt":
            os.startfile(str(folder))  # type: ignore[attr-defined]
        else:
            import subprocess
            subprocess.Popen(["open", str(folder)] if os.uname().sysname == "Darwin" else ["xdg-open", str(folder)])
```

Wire the execute button in `_build_widgets` — find this line:

```python
        ttk.Button(self, text="합치기 실행").grid(row=5, column=2, sticky="e", **pad)
```

Replace with:

```python
        ttk.Button(self, text="합치기 실행", command=self.on_execute).grid(row=5, column=2, sticky="e", **pad)
```

- [ ] **Step 2: Manual smoke test on macOS**

Run: `python -m word_merger`
- Pick a folder with 2+ .docx files.
- Click "합치기 실행".
- Confirm progress bar advances, completion dialog appears, output file is created.

- [ ] **Step 3: Commit**

```bash
git add src/word_merger/gui.py
git commit -m "feat(gui): execute merge in background thread with progress"
```

---

## Task 17: Entry point `__main__.py`

**Files:**
- Create: `src/word_merger/__main__.py`

- [ ] **Step 1: Write entry point**

```python
# src/word_merger/__main__.py
from word_merger.gui import main


if __name__ == "__main__":
    main()
```

- [ ] **Step 2: Verify**

Run: `python -m word_merger`
Expected: GUI window opens.

- [ ] **Step 3: Commit**

```bash
git add src/word_merger/__main__.py
git commit -m "feat: add module entry point"
```

---

## Task 18: PyInstaller build script

**Files:**
- Create: `build_exe.ps1`

- [ ] **Step 1: Write PowerShell build script**

```powershell
# build_exe.ps1 — run on Windows with PowerShell
# Usage: pwsh -File build_exe.ps1
$ErrorActionPreference = "Stop"

if (-not (Test-Path .venv)) {
    python -m venv .venv
}
. .\.venv\Scripts\Activate.ps1
pip install -e ".[dev,windows]"

pyinstaller --onefile --windowed `
    --name "WordMerger" `
    --hidden-import=win32com `
    --hidden-import=win32com.client `
    src/word_merger/__main__.py

Write-Host "Build complete. Output: dist\WordMerger.exe"
```

- [ ] **Step 2: Commit**

```bash
git add build_exe.ps1
git commit -m "build: add PyInstaller PowerShell build script"
```

> **Windows verification (deferred):** Run `pwsh -File build_exe.ps1` on a Windows machine. Confirm `dist\WordMerger.exe` launches and merges a sample folder.

---

## Task 19: README

**Files:**
- Create: `README.md`

- [ ] **Step 1: Write README**

```markdown
# Word Merger

지정된 폴더의 `.docx` 파일을 파일명 자연 정렬 순서로 하나의 합본 .docx로 합칩니다. 인접 문서 사이에 빈 페이지 1장을 자동 삽입하며, 각 원본의 머리글·바닥글·페이지 번호는 그대로 보존됩니다.

## 사용 방법 (사용자)

1. `WordMerger.exe` 더블클릭
2. **입력 폴더** 선택 — 합칠 .docx 파일들이 들어 있는 폴더
3. **출력 파일** 확인 — 기본값은 `<입력폴더>/합본_YYYYMMDD_HHMM.docx`
4. **엔진**은 보통 `자동`으로 두면 됩니다. PC에 Word가 설치되어 있으면 Word COM(고품질)을, 없으면 docxcompose(차선)를 사용합니다.
5. **합치기 실행**

### 파일 정렬

파일명 오름차순(자연 정렬)으로 합쳐집니다. 순서를 보장하려면 파일명에 번호를 붙이세요. 예: `01_서문.docx`, `02_본문.docx`, `10_부록.docx`.

### 자동 제외 파일

- Word 임시 잠금 파일: `~$*.docx`
- 숨김 파일: `.`로 시작
- 이전 실행 결과물: `합본_*.docx`
- 출력 파일 자체

### .doc 파일

레거시 `.doc` 파일은 합치기에서 제외됩니다(미리보기에 경고로 표시). 필요하면 Word에서 `.docx`로 다시 저장한 뒤 폴더에 넣으세요.

## 빌드 (개발자)

### macOS — 자동 테스트
```bash
python3 -m venv .venv
source .venv/bin/activate
pip install -e ".[dev]"
pytest
```

### Windows — .exe 빌드
PowerShell에서:
```powershell
pwsh -File build_exe.ps1
```
산출물: `dist\WordMerger.exe`

## 트러블슈팅

| 증상 | 해결 |
|---|---|
| "다음 파일이 다른 곳에서 열려 있습니다…" | Word에서 해당 파일을 닫고 다시 시도 |
| 출력 파일 권한 오류 | 출력 파일을 다른 위치(예: 바탕화면)로 변경 |
| 머리글/페이지 번호가 이상함 | 엔진을 `Word COM`으로 강제 (Word 설치 PC 한정) |
| Word 없는 PC에서 일부 OLE 개체 누락 | docxcompose의 알려진 한계 — 해당 PC에서 Word 설치 권장 |

## 라이선스

(미정)
```

- [ ] **Step 2: Commit**

```bash
git add README.md
git commit -m "docs: add README with usage and build instructions"
```

---

## Task 20: Final verification

- [ ] **Step 1: Full test suite passes on macOS**

Run: `pytest -v`
Expected: All tests pass except `test_word_com_merger.py` (SKIPPED — non-Windows).

- [ ] **Step 2: GUI smoke test**

Run: `python -m word_merger`
Confirm: window opens, browse works, merge completes on a real 3-file folder, output is valid Word document.

- [ ] **Step 3: Verify clean working tree**

Run: `git status`
Expected: nothing to commit (or only build artifacts that .gitignore should cover).

- [ ] **Step 4: Tag implementation milestone (optional)**

```bash
git tag v0.1.0
```

> **Windows handoff:** transfer the repo to a Windows machine, run `pwsh -File build_exe.ps1`, smoke test the .exe, then distribute.

---

## Notes for the implementer

- **Always write the failing test first.** TDD is the discipline this plan enforces — even where docxcompose "should already do this," prove it with a test before believing it.
- **One commit per logical change.** Don't bundle features. The plan's commit messages are starting points; tighten them as you go.
- **Don't add features not in this plan.** PDF output, drag-and-drop, cover pages — all explicitly out of scope (see spec §2 비요구사항).
- **macOS limitations are expected.** `WordComMerger` and the .exe build cannot be verified locally; deferred to a Windows pass.
