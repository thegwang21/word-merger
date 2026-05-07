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
