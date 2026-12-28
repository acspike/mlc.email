param(
    [string] $Python = '.\build\venv\Scripts\python.exe',
    [string] $Makensis = 'makensis.exe'
)

$ErrorActionPreference = 'Stop'
Push-Location $PSScriptRoot
try {
    & $Python -c "import platform, sys; sys.exit(not (sys.version_info[:2] == (3, 14) and sys.maxsize > 2**32 and platform.machine() == 'AMD64'))"
    if ($LASTEXITCODE) { throw 'Build with CPython 3.14 x64.' }
    $pythonLicense = & $Python -c "from pathlib import Path; import sys; print(Path(sys.base_prefix) / 'LICENSE.txt')"
    if ($LASTEXITCODE) { throw 'Could not locate the Python license.' }

    $freeze = @(
        '-m', 'PyInstaller', '--noconfirm', '--clean', '--onedir', '--windowed', '--noupx',
        '--name', 'mlc_email', '--specpath', 'build', '--workpath', 'build\pyinstaller',
        '--copy-metadata', 'comtypes', '--copy-metadata', 'html2text',
        '--copy-metadata', 'pystache', '--add-data', "$PSScriptRoot\LICENSE.txt:.",
        '--add-data', "${pythonLicense}:licenses/python", 'server.py'
    )
    & $Python @freeze
    if ($LASTEXITCODE) { throw 'PyInstaller failed.' }

    & $Makensis /WX mlc_email.nsi
    if ($LASTEXITCODE) { throw 'NSIS failed.' }
}
finally {
    Pop-Location
}
