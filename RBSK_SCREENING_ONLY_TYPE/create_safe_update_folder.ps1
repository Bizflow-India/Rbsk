$ErrorActionPreference = "Stop"

$source = Split-Path -Parent $MyInvocation.MyCommand.Path
$destination = Join-Path $source "RBSK_SAFE_UPDATE"
$resolvedSource = [System.IO.Path]::GetFullPath($source)
$resolvedDestination = [System.IO.Path]::GetFullPath($destination)

if (-not $resolvedDestination.StartsWith($resolvedSource, [System.StringComparison]::OrdinalIgnoreCase)) {
    throw "Unsafe update output path: $resolvedDestination"
}

if (Test-Path -LiteralPath $destination) {
    Get-ChildItem -LiteralPath $destination -Force | Remove-Item -Recurse -Force -ErrorAction SilentlyContinue
} else {
    New-Item -ItemType Directory -Path $destination | Out-Null
}

$programFiles = @(
    "RBSK_Easy_Launcher.pyw",
    "Students.py",
    "RUN_EXCEL_SCREENING.py",
    "RUN_SCREENING_NOW.py",
    "OPEN_RBSK_SCREENING_APP.bat",
    "RUN_SCREENING_ONLY.bat",
    "ONE_CLICK_INSTALL_AND_RUN.bat",
    "SETUP_RBSK.bat",
    "INSTALL_REQUIRED_FILES.bat",
    "CREATE_DESKTOP_SHORTCUT.bat",
    "create_shortcut.ps1",
    "README_1CLICK_SETUP.txt",
    "CREATE_SAFE_UPDATE_FOLDER.bat",
    "create_safe_update_folder.ps1",
    "SAFE_UPDATE_INSTRUCTIONS.txt"
)

$copied = 0
foreach ($name in $programFiles) {
    $sourceFile = Join-Path $source $name
    if (Test-Path -LiteralPath $sourceFile -PathType Leaf) {
        Copy-Item -LiteralPath $sourceFile -Destination (Join-Path $destination $name) -Force
        $copied++
    }
}

$forbidden = @(
    "rbsk_license.json",
    "rbsk_license.json.local_backup",
    "rbsk_saved_login.json",
    "logs",
    "rbsk_browser_profile",
    "rbsk_browser_profiles"
)
foreach ($name in $forbidden) {
    if (Test-Path -LiteralPath (Join-Path $destination $name)) {
        throw "Protected PC data was included unexpectedly: $name"
    }
}

$zipPath = Join-Path $source "RBSK_SAFE_UPDATE.zip"
if (Test-Path -LiteralPath $zipPath) {
    Remove-Item -LiteralPath $zipPath -Force
}
Compress-Archive -Path (Join-Path $destination "*") -DestinationPath $zipPath -Force

Write-Host ""
Write-Host "Safe update folder created successfully:" -ForegroundColor Green
Write-Host "  Folder: $destination"
Write-Host "  Zip:    $zipPath"
Write-Host ""
Write-Host "Program files included: $copied"
Write-Host "Licence, tokens, passwords, profiles, logs, progress, and Excel data are excluded."
Write-Host "Copy the CONTENTS of RBSK_SAFE_UPDATE or extract RBSK_SAFE_UPDATE.zip into the other PC's existing RBSK folder and choose Replace."

