# Zips the built kit for handing out: kit, ribbon add-in, import files, read-me.
# Usage: powershell -ExecutionPolicy Bypass -File package.ps1 -Version 0.3.0
param([string]$Root = $PSScriptRoot, [string]$Version = '0.3.0')
$ErrorActionPreference = 'Stop'
$stage = Join-Path $Root "build\Stationkeeper Macros $Version"
if (Test-Path $stage) { Remove-Item $stage -Recurse -Force }
New-Item -ItemType Directory -Force $stage | Out-Null
Copy-Item (Join-Path $Root 'build\Stationkeeper Macros Kit.dotm') $stage
Copy-Item (Join-Path $Root 'build\Stationkeeper Ribbon.dotm') $stage
Copy-Item (Join-Path $Root 'build\Import files') $stage -Recurse
# 1.73.0: the read-me's heading takes the version being packed, so it can't name an older one.
$readme = [IO.File]::ReadAllText((Join-Path $Root 'release\Read me first.txt'))
$headed = $readme -replace '\ASTATIONKEEPER MACROS \S+', "STATIONKEEPER MACROS $Version"
if (-not $headed.StartsWith("STATIONKEEPER MACROS $Version")) { throw 'Read me first.txt has no "STATIONKEEPER MACROS <version>" heading' }
[IO.File]::WriteAllText((Join-Path $stage 'Read me first.txt'), $headed, (New-Object Text.UTF8Encoding $false))
$zip = Join-Path $Root "build\StationkeeperMacros-$Version.zip"
if (Test-Path $zip) { Remove-Item $zip -Force }
Compress-Archive -Path $stage -DestinationPath $zip
Get-FileHash $zip -Algorithm SHA256 | ForEach-Object { "$($_.Hash)  $(Split-Path $zip -Leaf)" }
