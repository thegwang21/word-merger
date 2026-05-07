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
