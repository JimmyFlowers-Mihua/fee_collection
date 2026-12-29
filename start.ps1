$ErrorActionPreference = 'Stop'
Set-Location -LiteralPath $PSScriptRoot
$python = Join-Path $PSScriptRoot '.venv\Scripts\python.exe'
# Create a per-project environment once. Subsequent launches use the installed interpreter directly.
if (-not (Test-Path -LiteralPath $python)) {
    python -m venv .venv
    if ($LASTEXITCODE -ne 0) { exit $LASTEXITCODE }
}
& $python -c 'import pymupdf, PySide6.QtWidgets'
if ($LASTEXITCODE -ne 0) {
    & $python -m pip install -r requirements-desktop.txt
    if ($LASTEXITCODE -ne 0) { exit $LASTEXITCODE }
}
$pythonw = Join-Path $PSScriptRoot '.venv\Scripts\pythonw.exe'
Start-Process -FilePath $pythonw -ArgumentList '-m', 'invoice_organizer' -WorkingDirectory $PSScriptRoot
