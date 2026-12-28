param(
    [Parameter(Mandatory)]
    [string] $Installer,
    [string] $Python = 'python.exe'
)

$ErrorActionPreference = 'Stop'
$principal = [Security.Principal.WindowsPrincipal]::new([Security.Principal.WindowsIdentity]::GetCurrent())
if (-not $principal.IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)) {
    throw 'Run the installer test from an administrator PowerShell session.'
}

$product = 'SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\MLCEmailCOM'
$classes = @(
    'SOFTWARE\Classes\CLSID\{88A05252-816B-4214-AC83-05190632D498}',
    'SOFTWARE\Classes\MLC.Email',
    'SOFTWARE\Classes\MLC.Email.1'
)
function Assert-Unregistered {
    foreach ($view in 'Registry32', 'Registry64') {
        foreach ($hive in 'LocalMachine', 'CurrentUser') {
            $base = [Microsoft.Win32.RegistryKey]::OpenBaseKey($hive, $view)
            try {
                foreach ($path in $classes + $product) {
                    $key = $base.OpenSubKey($path)
                    if ($null -ne $key) {
                        $key.Dispose()
                        throw "Existing registration at $hive\$path in $view"
                    }
                }
            }
            finally { $base.Dispose() }
        }
    }
}

Assert-Unregistered
$installer = (Resolve-Path -LiteralPath $Installer).Path
$installDir = Join-Path $env:TEMP ("MLC Email COM test " + [guid]::NewGuid())
$uninstaller = Join-Path $installDir 'uninstall.exe'
try {
    foreach ($operation in 'Install', 'Upgrade') {
        $arguments = if ($operation -eq 'Install') { "/S /D=$installDir" } else { '/S' }
        $run = Start-Process -FilePath $installer -ArgumentList $arguments -Wait -PassThru
        if ($run.ExitCode) { throw "$operation failed with exit code $($run.ExitCode)." }
        if (-not (Test-Path -LiteralPath $uninstaller)) { throw 'Setup used an unexpected directory.' }
        & $Python "$PSScriptRoot\smoke.py"
        if ($LASTEXITCODE) { throw "$operation COM/SMTP smoke test failed." }
        Write-Output "$operation passed"
    }
}
finally {
    if (Test-Path -LiteralPath $uninstaller) {
        $run = Start-Process -FilePath $uninstaller -ArgumentList '/S' -Wait -PassThru
        if ($run.ExitCode) { throw "Uninstall failed with exit code $($run.ExitCode)." }
    }
    Assert-Unregistered
    if (Test-Path -LiteralPath (Join-Path $installDir 'mlc_email.exe')) {
        throw 'Uninstall left the COM executable behind.'
    }
}
Write-Output 'Uninstall passed'
