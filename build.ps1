# Compile NullMeta.exe (fichier unique, sans console)
# Usage : .\build.ps1
$ErrorActionPreference = "Stop"
Set-Location $PSScriptRoot

if (-not (Test-Path ".venv")) {
    python -m venv .venv
}
& .\.venv\Scripts\python -m pip install --quiet --upgrade pip
& .\.venv\Scripts\python -m pip install --quiet -r requirements.txt pyinstaller

& .\.venv\Scripts\pyinstaller --noconfirm --clean --onefile --windowed `
    --name NullMeta `
    --collect-all tkinterdnd2 `
    --distpath dist --workpath build --specpath build `
    src\app.py

Write-Host "`nTerminé : dist\NullMeta.exe" -ForegroundColor Green
