# Builds dist\Study Buddy.exe, the single file students download.
# Run from this folder:  powershell -ExecutionPolicy Bypass -File build.ps1
$ErrorActionPreference = 'Stop'
Set-Location $PSScriptRoot

if (-not (Test-Path .venv)) {
    py -3.12 -m venv .venv
    .\.venv\Scripts\python -m pip install --upgrade pip
}
.\.venv\Scripts\python -m pip install -r requirements.txt

.\.venv\Scripts\python tools\make_icon.py
.\.venv\Scripts\python tools\version_info.py

.\.venv\Scripts\pyinstaller --noconfirm --clean --onefile --windowed `
    --name "Study Buddy" `
    --icon assets\icon.ico `
    --version-file build\version_info.txt `
    --add-data "app\ui;ui" `
    --paths app `
    --collect-submodules winrt `
    --exclude-module tkinter --exclude-module reportlab `
    app\main.py

Write-Host "`nBuilt: $PSScriptRoot\dist\Study Buddy.exe"
