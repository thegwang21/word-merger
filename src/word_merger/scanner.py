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
