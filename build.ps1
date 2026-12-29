# Compile NullMeta.exe (fichier unique, sans console)
# Usage : .\build.ps1
$ErrorActionPreference = "Stop"
Set-Location $PSScriptRoot
$root = $PSScriptRoot

if (-not (Test-Path ".venv")) {
    python -m venv .venv
}
$py = Join-Path $root ".venv\Scripts\python.exe"
& $py -m pip install --quiet --upgrade pip
& $py -m pip install --quiet -r requirements.txt pyinstaller
if ($LASTEXITCODE -ne 0) { throw "Installation des dépendances impossible" }

& $py tools\make_version_file.py "$root\build\version_info.txt"

& $py -m PyInstaller --noconfirm --clean --onefile --windowed `
    --name NullMeta `
    --icon "$root\assets\nullmeta.ico" `
    --add-data "$root\assets\nullmeta.ico;." `
    --version-file "$root\build\version_info.txt" `
    --collect-all tkinterdnd2 `
    --paths "$root\src" `
    --distpath "$root\dist" --workpath "$root\build" --specpath "$root\build" `
    src\app.py
if ($LASTEXITCODE -ne 0) { throw "La compilation a échoué" }

Write-Host "`nTerminé : dist\NullMeta.exe" -ForegroundColor Green
