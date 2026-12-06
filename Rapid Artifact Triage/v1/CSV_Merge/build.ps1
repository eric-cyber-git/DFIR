<#
    Builds dist\winir-merge.exe, a single-file executable of winir.py and
    CSV_Merge.py with CF_config.json bundled. Run from this folder on Windows:
    PyInstaller builds for the platform it runs on.

        powershell -ExecutionPolicy Bypass -File .\build.ps1
#>
$ErrorActionPreference = "Stop"
Set-Location $PSScriptRoot

python -m venv .venv-build
.\.venv-build\Scripts\python.exe -m pip install --upgrade pip
.\.venv-build\Scripts\python.exe -m pip install -r requirements-build.txt

# pandas loads xlsxwriter by engine name at runtime, which PyInstaller's
# import analysis does not see, so it is named explicitly.
.\.venv-build\Scripts\pyinstaller.exe --onefile --clean --name winir-merge `
    --add-data "CF_config.json;." `
    --hidden-import xlsxwriter `
    winir.py

Write-Host "Built: $PSScriptRoot\dist\winir-merge.exe"
