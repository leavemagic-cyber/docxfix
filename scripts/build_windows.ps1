param(
    [string]$Name = "DocxFix-windows-x64"
)

$ErrorActionPreference = "Stop"
$repoRoot = Split-Path -Parent $PSScriptRoot

Push-Location $repoRoot
try {
    python -m PyInstaller `
        --noconfirm `
        --clean `
        --onefile `
        --windowed `
        --name $Name `
        --icon "src\docxfix\web\assets\docxfix.ico" `
        --collect-data docxfix `
        src\docxfix\__main__.py
    if ($LASTEXITCODE -ne 0) {
        throw "PyInstaller failed with exit code $LASTEXITCODE"
    }
    python scripts\make_demo.py build\docxfix-smoke-input.docx
    if ($LASTEXITCODE -ne 0) {
        throw "Synthetic fixture generation failed with exit code $LASTEXITCODE"
    }
    & "$PSScriptRoot\smoke_windows.ps1" `
        -Executable "dist\$Name.exe" `
        -Fixture "build\docxfix-smoke-input.docx"
} finally {
    Pop-Location
}
