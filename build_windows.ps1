param(
    [string]$PythonExe = "C:\Python314\python.exe"
)

$ErrorActionPreference = 'Stop'
Set-Location $PSScriptRoot

if (-not (Test-Path $PythonExe)) { throw "Python executable not found: $PythonExe" }

& $PythonExe -m pip install --upgrade pip pyinstaller
if ($LASTEXITCODE -ne 0) { throw 'Failed to install or upgrade build dependencies.' }
& $PythonExe -m pip install -r requirements.txt
if ($LASTEXITCODE -ne 0) { throw 'Failed to install project dependencies.' }
& $PythonExe -m unittest -v
if ($LASTEXITCODE -ne 0) { throw 'Unit tests failed.' }

New-Item -ItemType Directory -Force build\dist | Out-Null
New-Item -ItemType Directory -Force build\work | Out-Null

& $PythonExe -m PyInstaller `
    --noconfirm --clean --onedir --windowed `
    --name StatConvert `
    --icon build\StatConvert.ico `
    --distpath build\dist `
    --workpath build\work `
    --paths . `
    --add-data "app.py;." `
    --add-data "engine.py;." `
    --add-data "yoy.py;." `
    --add-data "yoy_ui.py;." `
    --add-data "assets;assets" `
    --collect-all streamlit `
    --collect-all altair `
    launcher.py
if ($LASTEXITCODE -ne 0) { throw 'PyInstaller failed to build the application.' }

if (-not (Test-Path "build\dist\StatConvert\StatConvert.exe")) {
    throw 'PyInstaller output was not created.'
}

$innoCandidates = @(
    "C:\Program Files (x86)\Inno Setup 7\ISCC.exe",
    "C:\Program Files\Inno Setup 7\ISCC.exe",
    "C:\Program Files (x86)\Inno Setup 6\ISCC.exe",
    "C:\Program Files\Inno Setup 6\ISCC.exe"
)
$inno = $innoCandidates | Where-Object { Test-Path $_ } | Select-Object -First 1
if ($inno) {
    & $inno build\StatConvert.iss
    if ($LASTEXITCODE -ne 0) { throw 'Inno Setup failed to build the installer.' }
} else {
    Write-Warning 'Inno Setup was not found. A PyInstaller package was created, but StatConvert_Setup.exe was not.'
}
