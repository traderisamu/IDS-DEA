# Shortcut.ps1 - create or remove the per-user Start Menu shortcut.
#
# Called by install.bat / uninstall.bat so the batch files never have to
# contain nested quoting or parentheses.
#
# Usage:
#   powershell -NoProfile -ExecutionPolicy Bypass -File Shortcut.ps1 ^
#       -Action create -Target "C:\...\IDS_IES_Filler_Tool.exe" ^
#       -WorkingDirectory "C:\..." -Name "IDS-IES Filler Tool"
#
#   powershell -NoProfile -ExecutionPolicy Bypass -File Shortcut.ps1 ^
#       -Action remove -Name "IDS-IES Filler Tool"
param(
    [Parameter(Mandatory = $true)]
    [ValidateSet('create', 'remove')]
    [string]$Action,

    [string]$Target,
    [string]$WorkingDirectory,
    [string]$Name = 'IDS-IES Filler Tool',
    [string]$Description = 'IDS / IES Filler Tool'
)

$programs = [Environment]::GetFolderPath('Programs')
if (-not $programs) {
    Write-Error 'Could not find the per-user Start Menu folder.'
    exit 1
}

$lnk = Join-Path $programs ($Name + '.lnk')

if ($Action -eq 'remove') {
    if (Test-Path -LiteralPath $lnk) {
        Remove-Item -LiteralPath $lnk -Force
        Write-Host "Removed $lnk"
    }
    else {
        Write-Host "No shortcut to remove at $lnk"
    }
    exit 0
}

if (-not $Target) {
    Write-Error 'create needs -Target'
    exit 1
}
if (-not (Test-Path -LiteralPath $Target)) {
    Write-Error "Target not found: $Target"
    exit 1
}
if (-not $WorkingDirectory) {
    $WorkingDirectory = Split-Path -Parent $Target
}

$shell = New-Object -ComObject WScript.Shell
$sc = $shell.CreateShortcut($lnk)
$sc.TargetPath = $Target
$sc.WorkingDirectory = $WorkingDirectory
$sc.IconLocation = "$Target,0"
$sc.Description = $Description
$sc.Save()

if (Test-Path -LiteralPath $lnk) {
    Write-Host "Created $lnk"
    exit 0
}

Write-Error "Could not create $lnk"
exit 1
