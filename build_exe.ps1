param(
    [string]$Python = "python"
)

$ErrorActionPreference = "Stop"
$entrySpec = Join-Path $PSScriptRoot "BOM_Toolbox.spec"
$pythonCommand = (Get-Command -Name $Python -CommandType Application -ErrorAction Stop).Source

Push-Location $PSScriptRoot
try {
    & $pythonCommand -m PyInstaller --clean --noconfirm $entrySpec
    if ($LASTEXITCODE -ne 0) {
        throw "PyInstaller failed with exit code $LASTEXITCODE."
    }
} finally {
    Pop-Location
}

Write-Host ""
Write-Host "Build finished:"
Write-Host (Join-Path $PSScriptRoot "dist\BOM_Toolbox.exe")
