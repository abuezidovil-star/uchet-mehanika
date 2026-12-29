param(
    [switch]$Test,
    [switch]$Personal,
    [switch]$Clean,
    [switch]$ReplaceData,
    [switch]$Win7,
    [string]$DataFrom = "",
    [string]$Iscc = ""
)

$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $PSScriptRoot
$python = Join-Path $root "runtime\python.exe"
$iss = Join-Path $PSScriptRoot "uchet.iss"
$version = (Get-Content (Join-Path $root "version.json") -Raw | ConvertFrom-Json).version
if (-not $Iscc) {
    if ($Win7) {
        $Iscc = "D:\Tools\InnoSetup6\ISCC.exe"
    } else {
        $Iscc = "D:\Tools\InnoSetup\ISCC.exe"
    }
}

$profiles = @()
if ($Test) { $profiles += "Test" }
if ($Personal) { $profiles += "Personal" }
if ($Clean) { $profiles += "Clean" }
if ($profiles.Count -gt 1) {
    throw "Choose only one profile: -Test, -Personal or -Clean."
}
$profile = if ($profiles.Count -eq 1) { $profiles[0] } else { "Clean" }

if ($ReplaceData -and $profile -ne "Test") {
    throw "ReplaceData is only available for test builds. Personal/Clean never overwrite existing data."
}

$issText = [System.IO.File]::ReadAllText($iss)
if ($issText -notmatch '#define AppVersion "([^"]+)"') {
    throw "AppVersion not found in uchet.iss"
}
if ($Matches[1] -ne $version) {
    throw "AppVersion in uchet.iss ($($Matches[1])) differs from version.json ($version)."
}

if (-not (Test-Path $Iscc)) {
    $found = Get-Command iscc.exe -ErrorAction SilentlyContinue
    if ($found) {
        $Iscc = $found.Source
    } else {
        throw "Inno Setup compiler not found: $Iscc"
    }
}
if (-not (Test-Path $python)) {
    throw "Python runtime not found: $python"
}

function Invoke-Python([string[]]$arguments) {
    & $python @arguments
    if ($LASTEXITCODE -ne 0) {
        throw "Python command failed: $arguments"
    }
}

$buildRoot = Join-Path $root "build"
New-Item -ItemType Directory -Force -Path $buildRoot | Out-Null

if ($profile -eq "Personal") {
    $stage = Join-Path $buildRoot "data-personal"
    if (Test-Path $stage) { Remove-Item -Recurse -Force $stage }
    New-Item -ItemType Directory -Force -Path $stage | Out-Null

    $candidates = @()
    if ($DataFrom) { $candidates += $DataFrom }
    $candidates += (Join-Path $env:LOCALAPPDATA "UchetATGSM-Personal\data\uchet.db")
    $candidates += (Join-Path $env:LOCALAPPDATA "UchetATGSM-Test\data\uchet.db")
    $candidates += (Join-Path $root "data\uchet.db")
    $sourceDb = $null
    foreach ($candidate in $candidates) {
        if ($candidate -and (Test-Path -LiteralPath $candidate)) {
            $sourceDb = $candidate
            break
        }
    }
    if (-not $sourceDb) {
        throw "Personal data source not found. Use -DataFrom <path>."
    }
    $stamp = Get-Date -Format "yyyyMMdd-HHmmss"
    $backupDir = Join-Path $root "backup"
    New-Item -ItemType Directory -Force -Path $backupDir | Out-Null
    Copy-Item -LiteralPath $sourceDb -Destination (Join-Path $backupDir "personal_build_$stamp.db") -Force
    $targetDb = Join-Path $stage "uchet.db"
    Invoke-Python @(
        "-c",
        "import sqlite3,sys; s=sqlite3.connect(sys.argv[1]); d=sqlite3.connect(sys.argv[2]); s.backup(d); d.close(); s.close()",
        $sourceDb,
        $targetDb
    )
    $reportSrc = Join-Path $root "data\gsm_report"
    if (Test-Path -LiteralPath $reportSrc) {
        Copy-Item -Recurse -LiteralPath $reportSrc -Destination (Join-Path $stage "gsm_report") -Force
    }
    Write-Host "Personal data source: $sourceDb"
} elseif ($profile -eq "Clean") {
    $stage = Join-Path $buildRoot "data-clean"
    if (Test-Path $stage) { Remove-Item -Recurse -Force $stage }
    New-Item -ItemType Directory -Force -Path $stage | Out-Null
    $targetDb = Join-Path $stage "uchet.db"
    Invoke-Python @(
        "-c",
        "import sys; sys.path.insert(0, sys.argv[1]); from core import db; db.init_db(sys.argv[2]); print('Clean DB created')",
        $root,
        $targetDb
    )
}

if ($profile -eq "Test") {
    $db = Join-Path $root "data\uchet.db"
    if (Test-Path $db) {
        Invoke-Python @(
            "-c",
            "import sqlite3, sys; c = sqlite3.connect(sys.argv[1]); c.execute('PRAGMA wal_checkpoint(TRUNCATE)'); c.close()",
            $db
        )
    }
}

# Checkpoint the staged snapshot too (so no WAL is needed in the installer).
$stagedDb = switch ($profile) {
    "Personal" { Join-Path $buildRoot "data-personal\uchet.db" }
    "Clean" { Join-Path $buildRoot "data-clean\uchet.db" }
    default { $null }
}
if ($stagedDb -and (Test-Path -LiteralPath $stagedDb)) {
    Invoke-Python @(
        "-c",
        "import sqlite3, sys; c = sqlite3.connect(sys.argv[1]); c.execute('PRAGMA wal_checkpoint(TRUNCATE)'); c.close()",
        $stagedDb
    )
}

$defines = @()
if ($profile -eq "Personal") { $defines += "/DPERSONAL_BUILD=1" }
elseif ($profile -eq "Test") { $defines += "/DTEST_BUILD=1" }
else { $defines += "/DCLEAN_BUILD=1" }
if ($ReplaceData) { $defines += "/DREPLACE_DATA=1" }
if ($Win7) { $defines += "/DWIN7_BUILD=1" }

$ErrorActionPreference = "Continue"
& $Iscc @defines $iss
$compileCode = $LASTEXITCODE
$ErrorActionPreference = "Stop"
if ($compileCode -ne 0) {
    throw "Inno Setup compilation failed."
}

$name = switch ($profile) {
    "Personal" { "UchetMehanika-Personal-$version.exe" }
    "Test" { "UchetMehanika-Test-$version.exe" }
    default { "UchetMehanika-Clean-$version.exe" }
}
if ($Win7) { $name = $name -replace '\.exe$', '-Win7.exe' }
$installer = Join-Path (Join-Path $root "dist") $name
if (-not (Test-Path $installer)) {
    throw "Installer was not created: $installer"
}
Write-Host "Profile: $profile"
Write-Host "Installer: $installer"
