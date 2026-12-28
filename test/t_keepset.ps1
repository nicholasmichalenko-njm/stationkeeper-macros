# Checks tools\keepset.ps1 without Word and without the registry: powershell -File test\t_keepset.ps1
$ErrorActionPreference = 'Stop'
. (Join-Path (Split-Path -Parent $PSScriptRoot) 'tools/keepset.ps1')
$script:reg = @{}
$script:broken = ''
function Get-PersonValue([string]$Key, [string]$Name) { [string]$script:reg["$Key|$Name"] }
function Set-PersonValue([string]$Key, [string]$Name, [string]$Value) {
    if ($Name -eq $script:broken) { throw 'refused' }
    if ($Value) { $script:reg["$Key|$Name"] = $Value } else { $script:reg.Remove("$Key|$Name") }
}
$fails = 0
function Check([string]$name, [bool]$ok) { if (-not $ok) { $script:fails++ }; Write-Output ("{0}  {1}" -f $(if ($ok) { 'PASS' } else { 'FAIL' }), $name) }
$dir = Join-Path ([IO.Path]::GetTempPath()) ('keepset ' + [guid]::NewGuid().ToString('n'))
$work = Join-Path $dir 'work [1]'            # a bracket in a path is a letter here, not a pattern
$file = Join-Path $dir 'yours.json'
$set = @(@{ Key = 'M'; Name = 'backupDir' }, @{ Key = 'L'; Name = 'folder' }, @{ Key = 'R'; Name = 'reports' })
$tests = Join-Path $work 'Test backups'

$reg['M|backupDir'] = 'D:\Mine'; $reg['L|folder'] = 'D:\Effort'
$k = Save-PersonSettings $file $work $set
$reg['M|backupDir'] = $tests; $reg.Remove('L|folder'); $reg['R|reports'] = Join-Path $work 'r'
$bad = @(Restore-PersonSettings $file $k)
Check 'a whole run puts every setting back' ($bad.Count -eq 0 -and $reg['M|backupDir'] -eq 'D:\Mine' -and $reg['L|folder'] -eq 'D:\Effort')
Check 'a setting that was not there is not there after' (-not $reg.ContainsKey('R|reports'))
Check 'the file goes once all are back' (-not (Test-Path $file))

[void](Save-PersonSettings $file $work $set)
$reg['M|backupDir'] = $tests; $reg.Remove('L|folder')      # stopped here: nothing put back
$k = Save-PersonSettings $file $work $set
[void](Restore-PersonSettings $file $k)
Check 'the run after a stopped one puts the settings back' ($reg['M|backupDir'] -eq 'D:\Mine' -and $reg['L|folder'] -eq 'D:\Effort')

[void](Save-PersonSettings $file $work $set)
$reg['M|backupDir'] = 'E:\New'                              # stopped, then chosen again by the person
$k = Save-PersonSettings $file $work $set
[void](Restore-PersonSettings $file $k)
Check 'a folder chosen after a stopped run is kept' ($reg['M|backupDir'] -eq 'E:\New')

$reg['M|backupDir'] = Join-Path $work 'Stationkeeper Macros backups'
$k = Save-PersonSettings $file $work $set
[void](Restore-PersonSettings $file $k)
Check 'the tests'' own folder is never taken for the person''s' (-not $reg.ContainsKey('M|backupDir'))

$near = "$work-old"
$reg['M|backupDir'] = $near
$k = Save-PersonSettings $file $work $set
[void](Restore-PersonSettings $file $k)
Check 'a folder whose name only begins like the tests'' own is the person''s' ($reg['M|backupDir'] -eq $near)

$reg['M|backupDir'] = 'D:\Mine'
$k = Save-PersonSettings $file $work $set
$reg['M|backupDir'] = $tests; $reg['L|folder'] = $tests; $broken = 'backupDir'
$bad = @(Restore-PersonSettings $file $k)
Check 'one that fails does not stop the others, is named, and the file stays' ($bad.Count -eq 1 -and $bad[0] -like 'backupDir:*' -and $reg['L|folder'] -eq 'D:\Effort' -and (Test-Path $file))
$broken = ''
Set-Content $file '{ broken'
$reg['M|backupDir'] = 'D:\Mine'
$k = Save-PersonSettings $file $work $set
Check 'a damaged file is no trouble' ($k[0].Value -eq 'D:\Mine')
Remove-Item -LiteralPath $dir -Recurse -Force
Write-Output "RESULT: $fails failed."
exit $fails
