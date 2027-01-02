# Tests the kit on a sample template laid out like a colleague's: all macros in one module (plus one more).
# Runs each step in its own hidden Word. Changes no Word or Windows settings, and puts the macros' own settings back (tools\keepset.ps1).
# Word started by automation can always read VBA projects, so the access-off case is tested by hand (see TESTING.md).
# Usage: powershell -ExecutionPolicy Bypass -File test.ps1 [-Root <repo folder>]
param([string]$Root = $PSScriptRoot)
$ErrorActionPreference = 'Stop'
. (Join-Path $Root 'tools\wordjob.ps1')
. (Join-Path $Root 'tools\keepset.ps1')

[string]$work = Join-Path $Root 'work'
[string]$kit = Join-Path $Root 'build\Stationkeeper Macros Kit.dotm'
[string]$sample = Join-Path $work 'Team Sample Template.dotm'
$results = New-Object System.Collections.Generic.List[string]
$fails = 0
function Check([string]$name, [bool]$ok, [string]$detail) {
    $script:results.Add(("{0}  {1}  {2}" -f ($(if ($ok) { 'PASS' } else { 'FAIL' })), $name, $detail))
    if (-not $ok) { $script:fails++ }
    Write-Output ("{0} {1} :: {2}" -f ($(if ($ok) { 'PASS' } else { 'FAIL' })), $name, $detail)
}
function OpenDoc($word, [string]$path, [bool]$readOnly = $false) {
    $a = $path; $b = $false; $c = $readOnly
    $word.Documents.Open([ref]$a, [ref]$b, [ref]$c)
}
function NewFrom($word, [string]$template) { $a = $template; $word.Documents.Add([ref]$a) }
# Word.Run right after a file opens can miss the file's macros for a moment; retry briefly.
function RunW($word, [string]$name, $arg) {
    for ($i = 1; $i -le 6; $i++) {
        try {
            if ($PSBoundParameters.ContainsKey('arg')) { $v = [string]$arg; return $word.Run($name, [ref]$v) }
            return $word.Run($name)
        }
        catch {
            if ($i -eq 6 -or $_.Exception.Message -notmatch '0x80020003') { throw }
            Start-Sleep -Milliseconds 700
        }
    }
}
function TR($word, [string]$macro) { RunW $word "SK_Test.$macro" }
function TR1($word, [string]$macro, [string]$a) { RunW $word "SK_Test.$macro" $a }

# D77: the tests' backups go in a folder of their own, and only that one is emptied. 'Stationkeeper Macros backups' beside it
# is the name the macros give a person's folder, and one there from an earlier run may hold a person's real backups.
[string]$bk = Join-Path $work 'Test backups'
Remove-Item $bk -Recurse -Force -ErrorAction SilentlyContinue
[void](New-Item -ItemType Directory -Force (Join-Path $bk 'install'))
$oldBk = Join-Path $work 'Stationkeeper Macros backups'
if (Test-Path $oldBk) { Write-Output "NOTE: $oldBk is from tests before 1.72.0 and is left as it is. It may hold real backups: move those out, then delete it." }
# Before 1.23.0 the tests kept an effort's workbook beside their documents. One there is now found and used, so it goes.
Remove-Item (Join-Path $work 'Fictional Effort Formatting.xlsx') -Force -ErrorAction SilentlyContinue
Remove-Item $sample -Force -ErrorAction SilentlyContinue
Get-ChildItem $work -Filter '~$*' -Force -ErrorAction SilentlyContinue | Remove-Item -Force -ErrorAction SilentlyContinue
$excelBefore = @(Get-Process EXCEL -ErrorAction SilentlyContinue | ForEach-Object Id)
$pptBefore = @(Get-Process POWERPNT -ErrorAction SilentlyContinue | ForEach-Object Id)
$setKey = 'HKCU:\Software\VB and VBA Program Settings\Stationkeeper Macros\Settings'
$linkKey = 'HKCU:\Software\VB and VBA Program Settings\Stationkeeper Tools\Link'
$repKey = 'HKCU:\Software\VB and VBA Program Settings\Stationkeeper Tools\Reports'
# A person's own backup folder, linked effort and reports folder are put back at the end, or by the next run when this one is
# stopped part way. The tests run with no reports folder.
$yours = Join-Path $work 'your-settings.json'
$kept = Save-PersonSettings $yours $work @(@{ Key = $setKey; Name = 'backupDir' }, @{ Key = $linkKey; Name = 'folder' }, @{ Key = $repKey; Name = 'folder' })
Set-PersonValue $setKey 'backupDir' (Join-Path $bk 'install')
Remove-ItemProperty $repKey -Name folder -ErrorAction SilentlyContinue
foreach ($k in @('Team Sample Template.dotm')) { Remove-Item "HKCU:\Software\VB and VBA Program Settings\Stationkeeper Macros\$k" -Recurse -ErrorAction SilentlyContinue }

# Guard: a dialog left open by Word (a VBA error, a security question) would stall a step for ever.
# Every 15 seconds look for one; if the same Word still shows it next time, note it and end that Word.
Remove-Item (Join-Path $work 'dialog.txt') -ErrorAction SilentlyContinue
$guard = Start-Job -ScriptBlock {
    param($r)
    $seen = ''
    while ($true) {
        Start-Sleep 15
        $pidNow = Get-Content (Join-Path $r 'work\word.pid') -ErrorAction SilentlyContinue
        $out = (& (Join-Path $r 'tools\watch.ps1') -Root $r 2>&1 | Out-String)
        if ($out -match 'WINDOW:') {
            if ($seen -eq "$pidNow") {
                Add-Content (Join-Path $r 'work\dialog.txt') $out
                & (Join-Path $r 'tools\watch.ps1') -Root $r -Kill | Out-Null
                $seen = ''
            } else { $seen = "$pidNow" }
        } else { $seen = '' }
    }
} -ArgumentList $Root

try {
    # 1. Sample template: macros in Module1 and Module2, plus the test harness. No kit yet.
    Invoke-WordJob -Root $Root -Job {
        param($word)
        $d = $word.Documents.Add()
        $d.VBProject.Name = 'TeamSample'
        foreach ($m in 'Module1', 'Module2', 'SK_Test') { [void]$d.VBProject.VBComponents.Import((Join-Path $Root "test\$m.bas")) }
        $d.Content.Text = 'Sample template body.'
        $fmt = 15; $p = $sample; $d.SaveAs2([ref]$p, [ref]$fmt)
        $d.Close([ref]0)
    }
    Check 'sample template made' (Test-Path $sample) $sample

    # 2. Install with Word's Organizer (no VBA editor involved).
    Invoke-WordJob -Root $Root -Job {
        param($word)
        $k = OpenDoc $word $kit $true
        $msg = RunW $word 'SK_Install.SK_InstallInto' $sample
        Check 'install via Organizer' ($msg -like 'Stationkeeper Macros is in*') ($msg -replace "`r", ' / ')
        $k.Close([ref]0)
    }

    # 4. Read the template's code: modules, comments, filtering.
    Invoke-WordJob -Root $Root -Job {
        param($word)
        $d = OpenDoc $word $sample
        Check 'an install backs up into the chosen folder' (@(Get-ChildItem (Join-Path $bk 'install') -Filter '*before kit*').Count -eq 1) ''
        $set = TR1 $word 'T_SetBackup' $bk
        Check 'backup folder chosen and kept' ($set -eq $bk) $set
        $scan = TR $word 'T_Scan'
        $ok = ($scan -like 'the VBA project | 8 | 2 |*') -and ($scan -match 'Module1.FitTablesToMargins') -and ($scan -notmatch 'HelperNotAMacro|NeedsArgs|ReturnsValue|AutoOpen|StationkeeperMacros|T_Scan')
        Check 'scan finds 8 macros in 2 modules, skips helpers/args/functions/Auto/kit' $ok $scan
        Check 'comment above Sub read' ($scan -match 'RepeatHeaderRows\{Repeats the header row') ''
        Check 'comment inside Sub read' ($scan -match 'ShowHiddenText\{Turns hidden text display on') ''
        Check 'separator lines skipped' ($scan -match 'UpdateAllFields\{Updates every field and table of contents\.\}') ''
        Check 'friendly titles' ((TR $word 'T_Friendly') -eq 'Find Broken Refs|Insert Caption Table|TOC Fix|Update TOC') (TR $word 'T_Friendly')
        $sum = TR $word 'T_ModelSummary'
        Check 'new template: all macros listed, none described' ($sum -match 'entries=8' -and $sum -match 'Not described') $sum
        $save = TR $word 'T_EditAndSave'
        Check 'catalog saves into the template' ($save -like 'Saved to Team Sample Template.dotm*') ($save -replace "`r", ' / ')
        $cat = TR $word 'T_CatalogPresent'
        Check 'catalog part present' ($cat -match 'urn:stationkeeper:macros:1') $cat
        $d.Close([ref]0)
    }

    # 5. Reopen: catalog persisted, menu search, admin, CSV round trip, shortcut + button.
    Invoke-WordJob -Root $Root -Job {
        param($word)
        $d = OpenDoc $word $sample
        $sum = TR $word 'T_ModelSummary'
        Check 'catalog survives close and reopen' (($sum -match 'In the menu') -and ($sum -match 'hist=1') -and ($sum -match 'cats=2')) $sum
        $all = TR1 $word 'T_MenuSearch' ''
        Check 'menu lists only macros put in the menu' ($all -like '3:*') $all
        $q = TR1 $word 'T_MenuSearch' 'alp'
        Check 'menu search by keyword prefix' (($q -like '3:*') -and ($q -match 'in keywords')) $q
        $q2 = TR1 $word 'T_MenuSearch' 'angle'
        Check 'menu search in description' ($q2 -match 'in description') $q2
        $q3 = TR1 $word 'T_MenuSearch' 'zzz'
        Check 'menu search with no match' ($q3 -eq '0:') $q3
        $adm = TR $word 'T_Admin'
        Check 'admin loads and edits' (($adm -match '^8 rows') -and ($adm -match 'pending')) $adm
        Check 'admin list has In menu and Description columns' (($adm -match 'Clear Direct Formatting \| Not set \| Missing') -and ($adm -match '\| Shown \| Written')) ''
        Check 'admin tabs and labels' (($adm -match 'Macros\|Categories\|Settings\|Bulk Tools\|Add from a Template\|History\|') -and ($adm -match 'A=What this macro affects') -and ($adm -match 'Ch=Does this change the document\?') -and ($adm -match 'also box=none')) ''
        $ttl = TR $word 'T_Title155'
        Check '1.55.0: button and tab words in title case (Chicago, small words lower, data kept)' ($ttl -eq 'Add to Effort List|Not a Term: This Effort|Link the Effort''s Folder...|Use v1.5 for kestrel_plan.docx|Pre-Award Look at the KSAT Link|Leave Out|Say "ksat" Here|Lists: 0 of 2 in Use|') $ttl
        Check 'Save disabled with nothing to save' ($adm -match 'gate0: pending=0 unticked=False ticked=False') ''
        Check 'Save needs Ready to save ticked' ($adm -match 'gate1: pending=\d+ unticked=False ticked=True') ''
        $csv = TR $word 'T_Csv'
        Check 'CSV export and import round trip (quotes, commas, line breaks)' (($csv -match '8 row\(s\) read') -and ($csv -match '1 macro\(s\) changed: descriptions 1') -and ($csv -match 'line one\\nline two, with comma')) $csv
        $sc = TR $word 'T_Shortcut'
        Check 'shortcut and Add-ins button' (($sc -match 'Alt\+Shift\+M now opens') -and ($sc -match 'now has a Stationkeeper Macros button')) $sc
        $d.Save()
        $d.Close([ref]0)
    }

    # 6. A document based on the template (gate G3): read the catalog, run a macro, save from there.
    Invoke-WordJob -Root $Root -Job {
        param($word)
        $doc = NewFrom $word $sample
        $cat = TR $word 'T_CatalogPresent'
        Check 'G3 catalog read from a document based on the template' ($cat -match 'urn:stationkeeper:macros:1') $cat
        $m = TR1 $word 'T_MenuSearch' 'fields'
        Check 'G3 menu works from that document' ($m -match '^\d+:') $m
        $run = TR1 $word 'T_Run' 'Module2.WriteTestMarker'
        Check 'run a macro by Module.Macro' (($run -match '^True') -and ($doc.Content.Text -like 'SKTEST*')) "$run ; doc starts '$($doc.Content.Text.Substring(0,12))'"
        $save = TR $word 'T_EditAndSave'
        Check 'save the catalog from a document based on the template' ($save -like 'Saved to*') ($save -replace "`r", ' / ')
        $doc.Close([ref]0)
    }
    Invoke-WordJob -Root $Root -Job {
        param($word)
        $d = OpenDoc $word $sample
        $sum = TR $word 'T_ModelSummary'
        Check 'that save reached the template file' ($sum -match 'hist=2') $sum
        $d.Close([ref]0)
    }

    # 7. Macro moves to another module: entry follows by name.
    Invoke-WordJob -Root $Root -Job {
        param($word)
        $d = OpenDoc $word $sample
        $cm1 = $d.VBProject.VBComponents.Item('Module1').CodeModule
        $start = $cm1.ProcStartLine('RepeatHeaderRows', 0)
        $count = $cm1.ProcCountLines('RepeatHeaderRows', 0)
        $code = $cm1.Lines($start, $count)
        $cm1.DeleteLines($start, $count)
        $d.VBProject.VBComponents.Item('Module2').CodeModule.AddFromString($code)
        $d.Save()
        $sum = TR $word 'T_ModelSummary'
        Check 'macro moved to Module2 keeps its description' ($sum -match 'Module2\.RepeatHeaderRows\[In the menu/Tables/Module1\.RepeatHeaderRows\]') $sum
        $d.Close([ref]0)
    }


    # 7b. 0.2.0: health check, test runs, crash markers, one-step undo, needs check, test all.
    Invoke-WordJob -Root $Root -Job {
        param($word)
        $d = OpenDoc $word $sample
        [void]$d.VBProject.VBComponents.Import([string](Join-Path $Root 'test\Module3.bas'))
        $d.Save()
        $h = TR $word 'T_Health'
        Write-Output "HEALTH: $h"
        Check 'health points to Debug > Compile' ($h -match 'Debug > Compile') ''
        Check 'no missing libraries' ($h -match 'Every library the code uses is present') ''
        Check 'health: saves, closes or deletes files' ($h -match 'Module3.SaveCopyToC\{Saves, closes or deletes files') ''
        Check 'health: hides its own errors' ($h -match 'Module3.QuietErrors\{Hides its own errors') ''
        Check 'health: alerts off and never back on' ($h -match 'Module3.AlertsOff\{Turns Word alerts off') ''
        Check 'health: fixed file path' ($h -match 'Module3.FixedPath\{Uses a fixed file path') ''
        Check 'health: clean macros have no notes' ($h -notmatch 'Module1\.|Module2\.|TwoEdits') ''
        $t1 = TR1 $word 'T_TestOne' 'Module2.WriteTestMarker'
        Check 'test run passes on a scratch document and closes it' (($t1 -match '^Passed') -and ($t1 -match 'state=Passed') -and ($t1 -match 'docs=1')) $t1
        $t2 = TR1 $word 'T_TestOne' 'Module1.Nope'
        Check 'test run of a missing macro fails' (($t2 -match '^Failed') -and ($t2 -match 'state=Failed') -and ($t2 -match 'docs=1')) $t2
        $mk = TR $word 'T_Marker'
        Check 'a run that never finished shows Failed' ($mk -match '^Failed .*stopped with an error during a test') $mk
        $u = TR $word 'T_Undo'
        Check 'one Ctrl+Z undoes a whole macro run' ($u -match 'after run \[BBB AAA base\] after one undo \[base\]') $u
        $n = TR $word 'T_Needs'
        Check 'needs check: table and selection' ($n -match 'table:False\(Put the cursor in a table first.\) sel:False\(Select some text first.\) table after:True sel after:True whole:True') $n
        $ta = TR $word 'T_TestAll'
        Check 'test all runs the safe macros and skips the file-changing one' (($ta -match 'Passed: 12') -and ($ta -match 'Failed: 0') -and ($ta -match 'ends Word\): 1') -and ($ta -match 'docs=1')) $ta
        $d.Close([ref]0)
    }

    # 7c. 0.3.0: update from lists. Excel export, primary list edited in Excel, JSON.
    [string]$primaryX = Join-Path $work 'Macro primary list.xlsx'
    [string]$wordList = Join-Path $work 'Macro list.docx'
    [string]$jsonList = Join-Path $work 'macro list.json'
    Remove-Item $primaryX, $wordList, $jsonList -Force -ErrorAction SilentlyContinue
    $script:exported = ''
    Invoke-WordJob -Root $Root -Job {
        param($word)
        $d = OpenDoc $word $sample
        $x = TR $word 'T_ExportXlsx'
        Check 'export the list to Excel and read it back' (($x -match 'rows=13') -and ($x -match '\.xlsx')) $x
        $script:exported = ($x -split ' \| ')[0]
        [void](TR1 $word 'T_MakeDocxList' $wordList)
        $d.Close([ref]0)
    }
    # Edit the exported list in Excel, the way a person keeping the primary list would.
    $xl = New-Object -ComObject Excel.Application
    try {
        $xl.Visible = $false; $xl.DisplayAlerts = $false
        $wb = $xl.Workbooks.Open([string]$script:exported)
        $ws = $wb.Worksheets.Item('Macros')
        $last = $ws.UsedRange.Rows.Count
        for ($r = 2; $r -le $last; $r++) {
            $mac = [string]$ws.Cells.Item($r, 1).Text
            if ($mac -eq 'Module1.ShowHiddenText') { $ws.Cells.Item($r, 4).Value2 = 'From the primary list'; $ws.Cells.Item($r, 2).Value2 = ''; $ws.Cells.Item($r, 3).Value2 = 'View' }
            if ($mac -eq 'Module1.ClearDirectFormatting') { $ws.Cells.Item($r, 9).Value2 = 'Yes' }
        }
        $ws.Cells.Item($last + 1, 1).Value2 = 'Module9.NotHere'
        $ws.Cells.Item($last + 1, 4).Value2 = 'Not in this template'
        $wb.SaveAs($primaryX, 51)
        $wb.Close($false)
    }
    finally { $xl.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl) }
    $json = '{"macros": [' + "`n" +
        '  {"Macro": "Module1.TOCFix", "Description": "Updates every table of contents.\nSecond line with \"quotes\" and caf\u00e9.", "Category": "Fields", "Show in menu": true},' + "`n" +
        '  {"Macro": "Gone.Macro", "Title": "Not here"},' + "`n" +
        '  {"macro": "UpdateAllFields", "keywords": "fields, toc, f9", "workson": "Whole document", "note": null, "count": 3}' + "`n" + ']}'
    [IO.File]::WriteAllText($jsonList, $json, (New-Object System.Text.UTF8Encoding($true)))
    Invoke-WordJob -Root $Root -Job {
        param($word)
        $d = OpenDoc $word $sample
        $ux = TR1 $word 'T_UpdateFrom' $primaryX
        Write-Output "EXCEL: $ux"
        Check 'Excel list: preview counts the changes' (($ux -match 'PREVIEW 14 row\(s\) read') -and ($ux -match '2 macro\(s\) will change') -and ($ux -match 'skipped: Module9\.NotHere')) ''
        Check 'Excel list: description and category applied, blank title left alone' ($ux -match 'ShowHiddenText: title=Show Hidden Text\|cat=View\|desc=From the primary list') ''
        Check 'Excel list: Show in menu Yes applied' ($ux -match 'ClearDirectFormatting: [^#]*\|shown=1') ''
        $uw = TR1 $word 'T_UpdateFrom' $wordList
        Write-Output "WORD: $uw"
        Check 'a Word file is refused as a list, with the reason' ($uw -match 'A Word file cannot be read as a list') $uw
        $uj = TR1 $word 'T_UpdateFrom' $jsonList
        Write-Output "JSON: $uj"
        Check 'JSON list: escapes, unicode, true, bare macro name' (($uj -match 'TOCFix: [^#]*cat=Fields\|desc=Updates every table of contents\.\\nSecond line with "quotes" and caf.\.') -and ($uj -match 'TOCFix: [^#]*shown=1') -and ($uj -match 'UpdateAllFields: [^#]*kw=fields, toc, f9\|works=Whole document') -and ($uj -match 'skipped: Gone\.Macro')) ''
        $pl = TR1 $word 'T_PrimaryLabel' $primaryX
        Check 'primary list shown in the admin and its button turned on' (($pl -match 'Macro primary list\.xlsx') -and ($pl -match 'enabled=True')) $pl
        $d.Close([ref]0)
    }

    # 8. Update the kit in place (Organizer).
    Invoke-WordJob -Root $Root -Job {
        param($word)
        $k = OpenDoc $word $kit $true
        $msg = RunW $word 'SK_Install.SK_InstallInto' $sample
        Check 'install again (update) keeps the catalog' ($msg -like 'Stationkeeper Macros is in*') ($msg -replace "`r", ' / ')
        $k.Close([ref]0)
    }
    Invoke-WordJob -Root $Root -Job {
        param($word)
        $d = OpenDoc $word $sample
        $sum = TR $word 'T_ModelSummary'
        Check 'catalog intact after update' ($sum -match 'hist=2') $sum
        $na = TR $word 'T_NoAccess'
        Write-Output "NO ACCESS: $na"
        Check 'no access: catalog trusted, nothing marked missing' (($na -match 'by the saved catalog') -and ($na -notmatch 'Not found')) ''
        Check 'no access: menu still lists the 3 macros' ($na -match 'menu: 3:') ''
        Check 'no access: menu search works' ($na -match 'search: [1-9]') ''
        Check 'no access: admin opens' ($na -match 'admin: 8 rows') ''
        Check 'no access: reads .bas files, one module or many' ($na -match 'bas: 8 \|') ''
        Check 'no access: comments read from .bas' (($na -match 'Module1.RepeatHeaderRows\{Repeats the header row') -and ($na -match 'ShowHiddenText\{Turns hidden text')) ''
        Check 'no access: message explains the two ways forward' (($na -match 'Trust access to the VBA project object model') -and ($na -match 'Bulk tools > Read macros from .bas files')) ''
        $d.Close([ref]0)
    }


    # 9. 0.4.0: Stationkeeper Tools. Install into the sample, catalog arrives described, standards
    # workbook, then every tool on a document with one of each defect.
    [string]$stdX = Join-Path $work 'Team standards.xlsx'
    Remove-Item $stdX -Force -ErrorAction SilentlyContinue
    Invoke-WordJob -Root $Root -Job {
        param($word)
        $k = OpenDoc $word $kit $true
        $msg = RunW $word 'SK_Install.SK_InstallToolsInto' $sample
        Check 'tools install via Organizer' ($msg -like 'Stationkeeper Tools are in*(56 modules and 23 forms)*') ($msg -replace "`r", ' / ')
        $k.Close([ref]0)
    }
    Invoke-WordJob -Root $Root -Job {
        param($word)
        $d = OpenDoc $word $sample
        [void]$d.VBProject.VBComponents.Import([string](Join-Path $Root 'test\SKW_Test.bas'))
        $d.Save()
        $names = @($d.VBProject.VBComponents | ForEach-Object Name) -join ','
        Check 'tool modules are in the template' (($names -match 'SKW_Lib') -and ($names -match 'SKW_Tables') -and ($names -match 'SKW_Review') -and ($names -match 'SKW_Layout') -and ($names -match 'SKW_Captions') -and ($names -match 'SKW_Lists')) $names
        $vers = @('src\SK_Macros.bas', 'src\tools\SKW_Lib.bas' | ForEach-Object { [regex]::Match([IO.File]::ReadAllText((Join-Path $Root $_)), 'SKW?_VERSION As String = "([^"]+)"').Groups[1].Value })
        Check '1.65.0: the tool windows show the release''s own number (they said 1.25.0 up to 1.59.0)' (($vers[0].Length -gt 0) -and ($vers[0] -eq $vers[1])) ($vers -join ' and ')
        $tc = RunW $word 'SKW_Test.TW_ToolCount'
        Write-Output "TOOLS: $tc"
        Check 'catalog: 120 tools arrive described, categorised and in the menu (1.42.0: Remove Shapes from Headers and Footers, in Layout; 1.43.0: the Technical Edit category; 1.45.0: Rules in Use; 1.46.0: Mark Wrong Forms, in Acronyms; 1.50.0: Fix Dashes and Numbers, Fix List Punctuation, Fix Heading Case; 1.48.0: Apply Cross-reference Fixes; 1.59.0: Technical Edit Window; 1.65.0: the ten from his own macro list; 1.66.0: Quick Parts, Fix This Table, Update Field Codes (as Fix Numbers); 1.67.0: Insert Cross-reference, Insert Field Code, Fields split in two, and Safe Update All Fields folded into Update Field Codes; 1.68.0: Cross-references, one window, was Insert Cross-reference; 1.72.0: Deck Technical Edit Window; 1.77.0: Check People''s Names)' (($tc -like '120 |*') -and ($tc -match 'SKW_TeNames\.CheckPeoplesNames\[[^/]*/Technical Edit/Whole document/1\]') -and ($tc -match 'SKP_TeWindow\.DeckTechnicalEdit\[[^/]*/PowerPoint/Whole document/1\]') -and ($tc -match 'SKW_RefRange\.AddCrossReference\[[^/]*/Cross-references/Whole document/1\]') -and ($tc -match 'SKW_FieldNeed\.AddFieldCode\[[^/]*/Field Codes/At the cursor/1\]') -and ($tc -match 'SKW_Fields\.FindBrokenReferences\[[^/]*/Cross-references/') -and ($tc -match 'SKW_ListRef\.CrossReferenceNumberOnly\[[^/]*/Cross-references/') -and ($tc -match 'SKW_Parts\.QuickParts\[[^/]*/Layout/Whole document or the selection/1\]') -and ($tc -match 'SKW_FixTable\.FixThisTable\[[^/]*/Tables/Table at the cursor/1\]') -and ($tc -match 'SKW_Numbers\.FixNumbers\[[^/]*/Field Codes/Whole document/1\]') -and ($tc -match 'SKW_TeWindow\.TechnicalEdit\[[^/]*/Technical Edit/Whole document/1\]') -and ($tc -match 'SKW_Acronyms\.ShowChoicesOnPurpose\[[^/]*/Acronyms/Whole document/1\]') -and ($tc -match 'SKW_Acronyms\.TakeOutStationkeeperComments\[[^/]*/Acronyms/Whole document/1\]') -and ($tc -match 'SKW_PageFit\.FitToPageLimit\[[^/]*/Layout/Whole document/1\]') -and ($tc -match 'SKW_Fields\.ApplyCrossReferenceFixes\[[^/]*/Cross-references/Whole document/1\]') -and ($tc -match 'SKW_TeFix\.FixDashesAndNumbers\[[^/]*/Technical Edit/Whole document/1\]') -and ($tc -match 'SKW_TeLists\.FixListPunctuation\[[^/]*/Technical Edit/Whole document/1\]') -and ($tc -match 'SKW_TeLists\.FixHeadingCase\[[^/]*/Technical Edit/Whole document/1\]') -and ($tc -match 'SKW_Acronyms\.MarkWrongForms\[[^/]*/Acronyms/Whole document/1\]') -and ($tc -match 'SKW_TechEdit\.RulesInUse\[[^/]*/Technical Edit/Whole document/1\]') -and ($tc -match 'SKW_HFShapes\.RemoveHeaderFooterShapes\[[^/]*/Layout/Whole document or this section/1\]') -and ($tc -match 'SKW_KeepTogether\.KeepTogether\[[^/]*/Technical Edit/Whole document/1\]') -and ($tc -match 'SKW_TechEdit\.FixCapitals\[[^/]*/Technical Edit/') -and ($tc -match 'SKW_TechEdit\.AddAsProperNoun\[[^/]*/Technical Edit/Selection/1\]') -and ($tc -match 'SKW_Text\.TypographySweep\[[^/]*/Technical Edit/') -and ($tc -match 'SKW_Review\.BannedPhrasesReview\[[^/]*/Technical Edit/') -and ($tc -match 'SKW_Lists\.TypedListsFinder\[[^/]*/Technical Edit/') -and ($tc -match 'SKW_Workbooks\.NewWorkbook\[[^/]*/Tools setup/Template/1\]') -and ($tc -match 'SKW_Workbooks\.AddReadMeTab\[[^/]*/Tools setup/Template/1\]') -and ($tc -match 'SKW_Workbooks\.CheckThisWorkbook\[[^/]*/Tools setup/Template/1\]') -and ($tc -notmatch 'SKW_Proof\.|Work PC proofs|RemoveUnusedCustomStyles') -and ($tc -notmatch 'SafeUpdateAllFields') -and ($tc -match 'SKW_Tables\.ApplyTableRolesHere\[[^/]*/Tables/Table at the cursor/1\]') -and ($tc -notmatch 'ApplyTeamTableType|AddTableRolesSheet') -and ($tc -notmatch '/0\]|//')) ''
        $ttw = RunW $word 'SKW_Test.TW_Title155'
        Check '1.55.0: the tools'' button words in title case' ($ttw -ceq 'Write It Out Here|Keep the Acronym|Fix|Pick a Row: Then Fix|Make 3 in^3 Right') $ttw
        $ms = TR1 $word 'T_MenuSearch' 'broken'
        Check 'menu search finds a tool' ($ms -match '^[1-9]') $ms
        $sum = TR $word 'T_ModelSummary'
        Check 'own macros keep their catalog next to the tools' ($sum -match 'hist=2') ''
        $mk = RunW $word 'SKW_Test.TW_MakeStandards' $stdX
        Write-Output "STANDARDS: $mk"
        # 1.66.0: 24 allowed styles, not 25: Table Grid, a Word table style, is no longer in the starter workbook.
        Check 'standards workbook made and read' ((Test-Path $stdX) -and ($mk -match 'Allowed styles: 24, Table types: 2, Placeholders: 10') -and ($mk -match 'Standards: Team standards\.xlsx')) $mk
        $wts = @(Select-String -Path (Join-Path $Root 'src\tools\SKW_Lib.bas'), (Join-Path $Root 'src\tools\SKW_Setup.bas'), (Join-Path $Root 'src\tools\SKW_Styles.bas'), (Join-Path $Root 'src\tools\SKW_Tables.bas') -Pattern '"Table Grid"')
        Check '1.66.0: the starter workbook asks for no Word table style' ($wts.Count -eq 0) "$($wts.Count) lines name Table Grid"
        $d.Close([ref]0)
    }
    Invoke-WordJob -Root $Root -Job {
        param($word)
        $doc = NewFrom $word $sample
        $b = RunW $word 'SKW_Test.TW_BuildDefects'
        Check 'defect document built' ($b -match 'tables=3') $b
        $u0 = RunW $word 'SKW_Test.TW_UndoList'
        [void](RunW $word 'SKW_Test.TW_AllReports')
        $u1 = RunW $word 'SKW_Test.TW_UndoList'
        Check 'report tools leave the Undo list as it was' ($u0 -eq $u1) "before: $u0 ## after: $u1"
        $r = RunW $word 'SKW_Test.TW_Broken'
        Write-Output "BROKEN: $r"
        Check 'broken references: gone bookmark, missing file, link to nowhere; good ref not listed' (($r -like '3 broken*') -and ($r -match 'bookmark Gone') -and ($r -match 'missing\.docx') -and ($r -match 'NoSuchPlace') -and ($r -notmatch 'bookmark Intro')) ''
        $r = RunW $word 'SKW_Test.TW_FieldReport'
        Check 'field code report lists REF, SEQ, TOC, INCLUDETEXT, PAGE' (($r -match 'REF \d') -and ($r -match 'SEQ \d') -and ($r -match 'TOC \d') -and ($r -match 'INCLUDETEXT \d') -and ($r -match 'PAGE \d')) ($r.Substring(0, [Math]::Min(300, $r.Length)))
        $r = RunW $word 'SKW_Test.TW_Leftovers'
        Write-Output "LEFTOVERS: $($r.Substring(0, [Math]::Min(400, $r.Length)))"
        Check 'leftovers: comment, tracked change, hidden text, highlight, two placeholders, and the reference to the gone bookmark (1.74.0, D71)' ($r -match '^Comments 1, tracked changes [1-9]\d*, hidden text 1, highlights 1, placeholders 2, broken cross-references 1\.') ''
        $r = RunW $word 'SKW_Test.TW_Inspector'
        Check 'style inspector shows the hand-set font and size' (($r -match 'Paragraph style: Normal') -and ($r -match 'font Arial \(style: ') -and ($r -match 'size 14')) $r
        $r = RunW $word 'SKW_Test.TW_NonAllowed'
        Check 'non-allowed styles: Fancy Body listed, Heading 1 fine' (($r -like '1 style(s) not allowed, 0 required*') -and ($r -match 'Paragraph style Fancy Body used 1') -and ($r -notmatch 'style Heading 1 used')) ($r.Substring(0, [Math]::Min(300, $r.Length)))
        $prev = RunW $word 'SKW_Test.TW_NoStandards'
        $r = RunW $word 'SKW_Test.TW_NonAllowed'
        Check 'without a workbook: custom styles listed, built-in ones allowed' (($r -match 'Custom style \| Paragraph style Fancy Body') -and ($r -match 'built-in Word styles count as allowed')) ($r.Substring(0, [Math]::Min(300, $r.Length)))
        [void](RunW $word 'SKW_Test.TW_UseStandards' $prev)
        $r = RunW $word 'SKW_Test.TW_Direct'
        Write-Output "DIRECT: $($r.Substring(0, [Math]::Min(600, $r.Length)))"
        Check 'direct formatting: Arial and extra space found, bold and subscript treated as emphasis' (($r -match 'font Arial') -and ($r -match 'space after 30') -and ($r -notmatch 'Good paragraph')) ''
        $r = RunW $word 'SKW_Test.TW_Clear'
        Write-Output "CLEAR: $r"
        Check 'clear (selection): back to the style, bold kept, one Ctrl+Z restores' (($r -match 'Kept 1 piece') -and ($r -notmatch 'font=Arial size') -and ($r -match 'kept=-1') -and ($r -notmatch ' after=30 ##') -and ($r -match 'undo: font=Arial after=30')) ''
        $r = RunW $word 'SKW_Test.TW_Coauthor'
        Check 'co-authored file: changes blocked, reports still run' (($r -match 'clear: This document is on SharePoint or OneDrive with AutoSave on') -and ($r -match 'report: 3 broken')) $r
        $r = RunW $word 'SKW_Test.TW_Tables'
        Write-Output "TABLES: $($r.Substring(0, [Math]::Min(900, $r.Length)))"
        Check 'table audit: good table clean, bad and floating tables flagged' (($r -like '3 table(s) checked, 2 with findings*') -and ($r -match 'Header row does not repeat') -and ($r -match 'Rows can break') -and ($r -match 'Wider than the margins') -and ($r -match 'Floating') -and ($r -notmatch 'is not a Global table type') -and ($r -notmatch '\| 1 \| \d+ \|')) ''
        $r = RunW $word 'SKW_Test.TW_SafeUpdate'
        Write-Output "UPDATE: $r"
        Check 'Update Field Codes does what Safe Update All Fields did (1.67.0): included file kept, broken ref now shows, tracking restored' (($r -match 'kept as (it was|they were)') -and ($r -match 'include same=True locked=False brokenref=Error!') -and ($r -match 'track=True') -and ($r -match 'Track Changes was paused')) ''
        $r = RunW $word 'SKW_Test.TW_MenuRun'
        Check 'a report tool runs from the menu engine' ($r -match 'ran=True newdocs=1 state=Passed') $r
        $r = RunW $word 'SKW_Test.TW_TestAll'
        Write-Output "TESTALL: $r"
        Check 'test every macro with the tools in: none fail, reports closed, quiet flag cleared' (($r -match 'Failed: 0') -and ($r -match 'docs before=(\d+) after=\1') -and ($r -match 'quiet flag=$')) ''
        $doc.Close([ref]0)
    }

    # 1.67.0: Field Code Report leaves Word's own Show field codes as it was, read in the next Word, where it showed.
    $codes = @()
    foreach ($step in 'off', 'report', 'read') {
        $codes += @(Invoke-WordJob -Root $Root -JobArgs $step -Job {
            param($word, $step)
            if ($step -eq 'report') {
                $doc = NewFrom $word $sample
                [void](RunW $word 'SKW_Test.TW_BuildDefects')
                RunW $word 'SKW_Test.TW_FieldReport'
            } else {
                $doc = $word.Documents.Add()
                if ($step -eq 'off') { $doc.ActiveWindow.View.ShowFieldCodes = $false } else { "codes=$($doc.ActiveWindow.View.ShowFieldCodes)" }
            }
            $doc.Close([ref]0)
        })
    }
    Check '1.67.0: after Field Code Report, a new document does not show field codes' (("$codes" -match 'field\(s\) listed') -and ($codes[-1] -eq 'codes=False')) "$($codes[-1])"

    # 10. 0.5.0: batch 2 on a fresh defect document with the batch 2 defects added.
    Invoke-WordJob -Root $Root -Job {
        param($word)
        $doc = NewFrom $word $sample
        [void](RunW $word 'SKW_Test.TW_BuildDefects')
        $b = RunW $word 'SKW_Test.TW_BuildDefects2'
        Check 'batch 2 defects added' ($b -match 'sections=2 pictures=2') $b
        $u0 = RunW $word 'SKW_Test.TW_UndoList'
        [void](RunW $word 'SKW_Test.TW_AllReports')
        $u1 = RunW $word 'SKW_Test.TW_UndoList'
        Check 'all 18 report tools leave the Undo list as it was' ($u0 -eq $u1) "before: $u0 ## after: $u1"
        $r = RunW $word 'SKW_Test.TW_Report' 'SKW_SectionMap'
        Write-Output "SECTIONS: $($r.Substring(0, [Math]::Min(900, $r.Length)))"
        Check 'section map: two sections, the second landscape with its own footer' (($r -like '2 section(s) mapped*') -and ($r -match 'Landscape') -and ($r -match 'same as previous / own')) ''
        $r = RunW $word 'SKW_Test.TW_Report' 'SKW_CaptionAudit'
        Write-Output "CAPTIONS: $($r.Substring(0, [Math]::Min(900, $r.Length)))"
        Check 'caption audit: two tables without captions, one typed number, good table and figure fine' ($r -like 'No caption 2, wrong side 0, wrong label 0, typed numbers 1, repeated 0*') ''
        $r = RunW $word 'SKW_Test.TW_Report' 'SKW_KeepWithNextAudit'
        Write-Output "KEEP: $($r.Substring(0, [Math]::Min(600, $r.Length)))"
        Check 'keep with next: the loose heading is listed' (($r -like 'Headings 1, captions [01], long chains 0*') -and ($r -match 'Loose heading')) ''
        $r = RunW $word 'SKW_Test.TW_Report' 'SKW_BreakHygiene'
        Write-Output "BREAKS: $($r.Substring(0, [Math]::Min(600, $r.Length)))"
        Check 'break hygiene: one page break (not the section break), one run of empty paragraphs, one line break' ($r -like 'Page breaks 1, column breaks 0, empty runs 1, line breaks 1, page break before 0*') ''
        $r = RunW $word 'SKW_Test.TW_Report' 'SKW_TypedListsFinder'
        Check 'typed lists: bullet, number and letter found; the real list is not' (($r -like '3 typed list*') -and ($r -match 'Typed bullet') -and ($r -match 'Typed number') -and ($r -match 'Typed letter') -and ($r -notmatch 'Real list item')) ($r.Substring(0, [Math]::Min(300, $r.Length)))
        $r = RunW $word 'SKW_Test.TW_Report' 'SKW_TOCCheck'
        Write-Output "TOC: $($r.Substring(0, [Math]::Min(600, $r.Length)))"
        Check 'TOC check: the two headings added later are missing' (($r -like 'Missing 2, no heading 0, old page numbers 0*') -and ($r -match 'Heading added later') -and ($r -match 'Loose heading')) ''
        $r = RunW $word 'SKW_Test.TW_Banned'
        Write-Output "BANNED: $r"
        Check 'banned phrases: two replaced as tracked changes, one flagged, a comment each, tracking put back' (($r -match 'Changed 2 as tracked changes and flagged 1') -and ($r -match 'comments\+3') -and ($r -match 'track=False')) ''
        $u = 1; [void]$doc.Undo([ref]$u)
        $r2 = RunW $word 'SKW_Test.TW_Report' 'SKW_PreDeliveryLeftovers'
        Check 'banned phrases: one Ctrl+Z takes the changes and comments back out' ($r2 -match '^Comments 1, tracked changes 1,') ($r2.Substring(0, [Math]::Min(120, $r2.Length)))
        $r = RunW $word 'SKW_Test.TW_Remap'
        $c1 = RunW $word 'SKW_Test.TW_StyleCount' 'Fancy Body'
        [void]$doc.Undo([ref]$u)
        $c2 = RunW $word 'SKW_Test.TW_StyleCount' 'Fancy Body'
        Check 'remap style: Fancy Body to Normal, a missing style skipped, one Ctrl+Z restores' (($r -match 'Remapped 1 paragraph') -and ($r -match 'No Such Style is not in this document') -and ($c1 -eq '0') -and ($c2 -eq '1')) "$r ## after=$c1 undo=$c2"
        $s0 = RunW $word 'SKW_Test.TW_SetNormalSize' '20'
        $r = RunW $word 'SKW_Test.TW_Import'
        $s1 = RunW $word 'SKW_Test.TW_NormalSize'
        [void]$doc.Undo([ref]$u)
        $s2 = RunW $word 'SKW_Test.TW_NormalSize'
        Write-Output "IMPORT: $r ## size set=$s0 after import=$s1 after one undo=$s2"
        Check 'import team styles: Normal comes back from the template and is listed' (($r -match 'changed: [^.]*Normal') -and ($s1 -ne '20')) "$r ## after=$s1"
        $script:importUndo = $s2
        $doc.Close([ref]0)
    }

    # 11. 0.6.0: batch 3 on a saved defect document (clean copy and PDF need a file).
    [string]$d6 = Join-Path $work 'Defects 0.6.docx'
    [string]$c6 = Join-Path $work 'Defects 0.6 - clean.docx'
    [string]$c62 = Join-Path $work 'Defects 0.6 - clean (2).docx'
    [string]$heron = Join-Path $work 'Heron fonts.xlsx'
    Copy-Item (Join-Path $Root 'test\fixtures\Heron Standards (new names).xlsx') $heron -Force
    [string]$p6 = Join-Path $work 'Defects 0.6.pdf'
    Remove-Item $d6, $c6, $c62, $p6 -Force -ErrorAction SilentlyContinue
    Invoke-WordJob -Root $Root -Job {
        param($word)
        $doc = NewFrom $word $sample
        [void](RunW $word 'SKW_Test.TW_BuildDefects')
        [void](RunW $word 'SKW_Test.TW_BuildDefects2')
        $b = RunW $word 'SKW_Test.TW_BuildDefects3' $d6
        Check 'batch 3 defects added and saved' (Test-Path $d6) $b
        $u0 = RunW $word 'SKW_Test.TW_UndoList'
        [void](RunW $word 'SKW_Test.TW_AllReports')
        $u1 = RunW $word 'SKW_Test.TW_UndoList'
        Check 'all 18 report tools leave the Undo list as it was (batch 3 document)' ($u0 -eq $u1) "before: $u0 ## after: $u1"
        $r = RunW $word 'SKW_Test.TW_Report' 'SKW_AcronymQuickCheck'
        Write-Output "ACRONYMS: $($r.Substring(0, [Math]::Min(1500, $r.Length)))"
        Check 'acronym quick check: labelled text only, RFP spelled out and on the list, SOW spelled out only later' (($r -match 'text only') -and ($r -match 'pictures and images are not scanned') -and ($r -match '\| RFP \| 1 \| \d+ \| Yes \| Yes \| Request for Proposal \|') -and ($r -match '\| SOW \| 2 \| \d+ \| No \(spelled out later\) \| No \|')) ''
        Check '1.41.0 (M-UO): Quick Check marks a term used only once and counts them; one used twice is not marked' (($r -match '\| RFP \| 1 \| \d+ \| Yes \| Yes \| Request for Proposal \| Yes \|') -and ($r -notmatch '\| SOW \| 2 (\|[^|]*){4}\| Yes \|') -and ($r -match '[1-9]\d* used only once \(write it out there or keep the acronym')) ''
        $r = RunW $word 'SKW_Test.TW_Report' 'SKW_TypographySweep'
        Check 'typography sweep: double space, space before punctuation, straight quotes, double hyphen, three dots, space at paragraph end' (($r -match 'Double space [1-9]') -and ($r -match 'Space before punctuation [1-9]') -and ($r -match 'Straight quote [1-9]') -and ($r -match 'Double hyphen [1-9]') -and ($r -match 'Three dots [1-9]') -and ($r -match 'Space at paragraph end [1-9]')) ($r.Substring(0, [Math]::Min(300, $r.Length)))
        $r = RunW $word 'SKW_Test.TW_Dictionaries'
        Check 'team dictionaries: says the list is empty' ($r -match 'lists no dictionaries') $r
        $r = RunW $word 'SKW_Test.TW_Report' 'SKW_FontNotAllowed'
        Check 'fonts: Arial and Courier New not allowed' (($r -match 'Not allowed \| Arial') -and ($r -match 'Not allowed \| Courier New')) ($r.Substring(0, [Math]::Min(300, $r.Length)))
        $r = RunW $word 'SKW_Test.TW_FontsWith' "$heron|SKW_FontNotAllowed"
        Check '1.70.0 (E22): fonts in Word, with the app''s own workbook: the Fonts allowed tab is read' (($r -match '(?<!Not )[Aa]llowed \| Arial') -and ($r -match 'Not allowed \| Courier New') -and ($r -match 'not on the Fonts allowed list') -and ($r -notmatch 'no Fonts allowed list')) ($r.Substring(0, [Math]::Min(400, $r.Length)))
        $r = RunW $word 'SKW_Test.TW_Entry' 'NonAllowedStyleReport'
        Check '1.7.0: Styles and Fonts Check is one report with both parts' (($r -match '## Styles and Fonts Check / ') -and ($r -match '2 check\(s\) run') -and ($r -match '\| Styles \|') -and ($r -match '\| Fonts \|') -and ($r -match 'Not allowed \| Arial')) ($r.Substring(0, [Math]::Min(500, $r.Length)))
        $r = RunW $word 'SKW_Test.TW_Entry' 'KeepWithNextAudit'
        Check '1.7.0: Pagination Check holds keep with next and the breaks' (($r -match '## Pagination Check / ') -and ($r -match '\| Keep with next \|') -and ($r -match '\| Breaks and spacing \| Page breaks')) ($r.Substring(0, [Math]::Min(500, $r.Length)))
        $r = RunW $word 'SKW_Test.TW_Entry' 'DeliveryCheck'
        Check '1.7.0: Delivery Check runs the 15 document checks into one report' (($r -match '## Delivery Check / ') -and ($r -match '15 check\(s\) run, [1-9]\d* with findings') -and ($r -match '\| Leftovers \|') -and ($r -match '\| Typography \|') -and ($r -notmatch 'Could not run')) ($r.Substring(0, [Math]::Min(900, $r.Length)))
        $sk = RunW $word 'SKW_Test.TW_SetSetting' 'DeliveryCheckSkip|Typography; Graphics'
        $r = RunW $word 'SKW_Test.TW_Entry' 'DeliveryCheck'
        Check '1.7.0: DeliveryCheckSkip leaves checks out and says so' (($r -match '13 check\(s\) run') -and ($r -match '\| Typography \| Left out \(DeliveryCheckSkip\)') -and ($r -match '\| Graphics \| Left out')) "$sk ## $($r.Substring(0, [Math]::Min(600, $r.Length)))"
        [void](RunW $word 'SKW_Test.TW_SetSetting' 'DeliveryCheckSkip|')
        $r = RunW $word 'SKW_Test.TW_Offer'
        Check '1.7.0: the fix is never offered while tests run' ($r -eq 'quiet=False') $r
        $r = RunW $word 'SKW_Test.TW_Report' 'SKW_PageLimitCounter'
        Check 'page limit counter: parts by top-level heading and the whole document' (($r -match 'page\(s\), 0 over the limit') -and ($r -match '\| Introduction \| 1 \|') -and ($r -match '\| Heading added later \|') -and ($r -match '\| Whole document \| 1 \|')) ($r.Substring(0, [Math]::Min(300, $r.Length)))
        $r = RunW $word 'SKW_Test.TW_Report' 'SKW_GraphicsAudit'
        Check 'graphics audit: two pictures, one without alt text' ($r -like '2 graphic(s): no alt text 1,*') ($r.Substring(0, [Math]::Min(300, $r.Length)))
        $r = RunW $word 'SKW_Test.TW_Clean' $c6
        Check 'metadata clean copy: author and company gone, the open document untouched' ((Test-Path $c6) -and ($r -match 'props=\[\|\]') -and ($r -match 'active=Defects 0\.6\.docx') -and ($r -match 'comment')) $r
        Check '1.69.0 (HT-1): the clean copy has none of Stationkeeper''s hidden tags, in the text or the header, and keeps Word''s own; the open document keeps them all' (($r -match '## copy: tags=0 sk=0 ref=True') -and ($r -match '## open: tags=3 sk=3 ref=True') -and ($r -notmatch 'could not be taken out')) $r
        $r = RunW $word 'SKW_Test.TW_CleanTwice' $c6
        Check '1.70.0 (E23): a second clean copy is "(2)", and the first, worked in since, is left as it was' (($r -match 'Saved a clean copy: [^/]*Defects 0\.6 - clean \(2\)\.docx') -and ($r -match 'The earlier copy, Defects 0\.6 - clean\.docx, is left as it was') -and ($r -match '## first: worked=True second: unsaved=\w+ worked=False')) $r
        Check '1.70.0 (E23): words not saved yet are in the copy and it says so; the open document is put back' (($r -match 'not saved yet\. The copy has them too') -and ($r -match 'second: unsaved=True') -and ($r -match '## open: words=False') -and ($r -notmatch 'last saved version')) $r
        $r = RunW $word 'SKW_Test.TW_Leftovers'
        Check '1.69.0 (HT-1): Pre-Delivery Leftovers lists them, a row for each kind' (($r -match 'Stationkeeper tags 3') -and ($r -match '2 hidden tags that say which Quick Part') -and ($r -match '1 hidden tag that says that a table') -and ($r -match 'File property SK Template')) ($r.Substring(0, [Math]::Min(400, $r.Length)))
        $r = RunW $word 'SKW_Test.TW_Pdf' $p6
        Check 'PDF with bookmarks saved' ((Test-Path $p6) -and ($r -match 'bytes=\d{4,}')) $r
        $r = RunW $word 'SKW_Test.TW_RemoveUnused'
        $e1 = RunW $word 'SKW_Test.TW_StyleExists' 'Unused Custom'
        $u = 1; [void]$doc.Undo([ref]$u)
        $e2 = RunW $word 'SKW_Test.TW_StyleExists' 'Unused Custom'
        $fb = RunW $word 'SKW_Test.TW_StyleExists' 'Fancy Body'
        Check 'remove unused custom styles: both unused ones go, Fancy Body stays, one Ctrl+Z brings them back' (($r -match 'Deleted 2 unused') -and ($r -match 'Unused Custom') -and ($r -match 'Unused Char') -and ($r -notmatch 'Fancy Body') -and ($e1 -eq 'False') -and ($e2 -eq 'True') -and ($fb -eq 'True')) "$r ## after=$e1 undo=$e2"
        $doc.Close([ref]0)
    }

    # 12. 0.7.0: utilities.
    [string]$d7 = Join-Path $work 'Defects 0.7.docx'
    Remove-Item $d7 -Force -ErrorAction SilentlyContinue
    Invoke-WordJob -Root $Root -Job {
        param($word)
        $doc = NewFrom $word $sample
        [void](RunW $word 'SKW_Test.TW_BuildDefects')
        [void](RunW $word 'SKW_Test.TW_BuildDefects2')
        [void](RunW $word 'SKW_Test.TW_BuildDefects3' $d7)
        $b = RunW $word 'SKW_Test.TW_BuildLists'
        $r = RunW $word 'SKW_Test.TW_Fields' 'lock'
        $lk = RunW $word 'SKW_Test.TW_FieldLocks'
        Check 'lock fields in the selection' (($r -match '^2 field\(s\) locked.*before=2 after=2') -and ($lk -eq 'LL')) "$r ## $lk"
        $r = RunW $word 'SKW_Test.TW_Fields' 'toggle'
        $lk = RunW $word 'SKW_Test.TW_FieldLocks'
        Check '1.7.0: Lock or Unlock Fields unlocks when every field there is locked' (($r -match '^2 field\(s\) unlocked') -and ($lk -eq 'uu')) "$r ## $lk"
        $r = RunW $word 'SKW_Test.TW_Fields' 'toggle'
        $lk = RunW $word 'SKW_Test.TW_FieldLocks'
        Check '1.7.0: and locks again when one is not' (($r -match '^2 field\(s\) locked') -and ($lk -eq 'LL')) "$r ## $lk"
        $r = RunW $word 'SKW_Test.TW_Fields' 'unlock'
        $lk = RunW $word 'SKW_Test.TW_FieldLocks'
        $r = RunW $word 'SKW_Test.TW_Fields' 'unlink'
        Check 'unlink fields: the two fields become plain text' ($r -match '^2 field\(s\) turned into plain text.*before=2 after=0') $r
        $u = 1; [void]$doc.Undo([ref]$u)
        $r2 = RunW $word 'SKW_Test.TW_Fields' 'lock'
        Check 'unlink: one Ctrl+Z brings the fields back' ($r2 -match 'before=2') $r2
        $r = RunW $word 'SKW_Test.TW_Convert'
        Write-Output "CONVERT: $r"
        Check 'convert to team list: markers gone, bullet to List Bullet, number and letter to List Number' (($r -match 'Converted 1 bullet\(s\) to List Bullet and 2 numbered') -and ($r -match 'List Bullet:Typed bullet one:') -and ($r -match 'List Number:Typed number one:') -and ($r -match 'List Number:Typed letter one:')) ''
        $w0 = RunW $word 'SKW_Test.TW_TableWidth' '2'
        $r = RunW $word 'SKW_Test.TW_Fit'
        $r = $r + ' ## width2=' + (RunW $word 'SKW_Test.TW_TableWidth' '2')
        [void]$doc.Undo([ref]$u)
        $w2 = RunW $word 'SKW_Test.TW_TableWidth' '2'
        Check 'fit all tables: the 9-inch table fits the 6.5-inch text width; one Ctrl+Z restores it' (($w0 -eq '9.00') -and ($r -match 'Fitted 1 of 3') -and ($r -match 'width2=6\.[45]\d') -and ($w2 -eq '9.00')) "before=$w0 $r undo=$w2"
        $r = RunW $word 'SKW_Test.TW_NextFinding'
        Write-Output "NEXT: $r"
        Check 'go to next finding walks the last report in the document' (($r -match '1: Finding 1 of \d+') -and ($r -match '2: Finding 2 of \d+') -and ($r -match 'sel=Bad head')) ''
        $r = RunW $word 'SKW_Test.TW_InsertAcronyms'
        $t1 = RunW $word 'SKW_Test.TW_TableCount'
        [void]$doc.Undo([ref]$u)
        $t2 = RunW $word 'SKW_Test.TW_TableCount'
        Check 'insert acronym list: one table with RFP and its meaning; one Ctrl+Z takes it out' (($r -match 'Inserted 1 acronym') -and ($r -match 'tables\+1') -and ($r -match 'RFP') -and ($r -match 'Request for Proposal') -and ([int]$t2 -eq ([int]$t1 - 1))) "$r ## undo tables $t1 to $t2"
        $r = RunW $word 'SKW_Test.TW_Reset'
        [void]$doc.Undo([ref]$u)
        $f2 = RunW $word 'SKW_Test.TW_FontName' 'typed in Arial'
        Check 'reset paragraph to style: Arial and bold gone; one Ctrl+Z restores' (($r -match '1 paragraph\(s\) back to their style') -and ($r -notmatch 'font=Arial') -and ($r -match 'kept=0') -and ($f2 -eq 'Arial')) "$r ## undo font=$f2"
        $r = RunW $word 'SKW_Test.TW_Shortcuts'
        Check 'tool shortcuts set in the template' (($r -match 'Ctrl\+Alt\+Shift\+N: next finding') -and ($r -match 'N=.*GoToNextFinding')) $r
        Check '1.67.0: a U key set to Safe Update All Fields opens Update Field Codes' (($r -match 'Ctrl\+Alt\+Shift\+U: update field codes') -and ($r -match 'U=.*FixNumbers')) $r
        $doc.Close([ref]0)
    }


    # 12b. 1.8.0: table roles on three fictional tables.
    [string]$rolesDoc = Join-Path $work 'Roles 1.8.docx'
    [string]$rolesCopy = Join-Path $work 'Roles 1.8 (tables styled).docx'
    [string]$macroStd = Join-Path $work 'Global Standards (with macro rows).xlsx'
    Copy-Item (Join-Path $Root 'test\fixtures\Global Standards (with macro rows).xlsx') $macroStd -Force
    [string]$reportsDir = Join-Path $work 'Reports 1.8.1'
    [string]$appStd = Join-Path $work 'Company Standards (app format 2).xlsx'
    [string]$quickDoc = Join-Path $work 'Quick 1.10.docx'
    [string]$quickT = Join-Path $work 'Quick 1.10 (tables).docx'
    [string]$quickC = Join-Path $work 'Quick 1.10 (captions).docx'
    [string]$quickN = Join-Path $work 'Quick 1.10 (numbers).docx'
    [string]$quickS = Join-Path $work 'Quick 1.10 (sequential).docx'
    Remove-Item $quickDoc, $quickT, $quickC, $quickN, $quickS -Force -ErrorAction SilentlyContinue
    [string]$headDoc = Join-Path $work 'Headers 1.12.docx'
    [string]$headCopy = Join-Path $work 'Headers 1.12 (landscape).docx'
    [string]$headCopyQ = Join-Path $work 'Headers 1.12 (quick part).docx'
    Remove-Item $headDoc, $headCopy, $headCopyQ -Force -ErrorAction SilentlyContinue
    [string]$chapDoc = Join-Path $work 'Chapters 1.13.docx'
    [string]$chapOn = Join-Path $work 'Chapters 1.13 (on).docx'
    [string]$chapOff = Join-Path $work 'Chapters 1.13 (off).docx'
    Remove-Item $chapDoc, $chapOn, $chapOff -Force -ErrorAction SilentlyContinue
    [string]$quickStd = Join-Path $work 'Global Standards (quick).xlsx'
    [string]$quickStdSeq = Join-Path $work 'Global Standards (quick sequential).xlsx'
    Copy-Item (Join-Path $Root 'test\fixtures\Global Standards (quick).xlsx') $quickStd -Force
    Copy-Item (Join-Path $Root 'test\fixtures\Global Standards (quick sequential).xlsx') $quickStdSeq -Force
    # The effort's workbook sits in a folder of its own: since 1.23.0 one beside a document is found and used.
    New-Item -ItemType Directory -Force (Join-Path $work 'Effort book') | Out-Null
    [string]$effStd = Join-Path $work 'Effort book\Fictional Effort Formatting.xlsx'
    Copy-Item (Join-Path $Root 'test\fixtures\Fictional Effort Formatting.xlsx') $effStd -Force
    [string]$capStd = Join-Path $work 'Global Standards (capture).xlsx'
    Copy-Item (Join-Path $Root 'test\fixtures\Global Standards (capture).xlsx') $capStd -Force
    [string]$admStd = Join-Path $work 'Global Standards (admins).xlsx'
    Copy-Item (Join-Path $Root 'test\fixtures\Global Standards (admins).xlsx') $admStd -Force
    Copy-Item (Join-Path $Root 'test\fixtures\Company Standards (app format 2).xlsx') $appStd -Force
    Remove-Item (Join-Path $work 'Roles 1.8 (tables styled) 3.docx') -Force -ErrorAction SilentlyContinue
    Remove-Item $reportsDir -Recurse -Force -ErrorAction SilentlyContinue
    Remove-Item (Join-Path $work 'Roles 1.8 (tables styled) 2.docx') -Force -ErrorAction SilentlyContinue
    Remove-Item $rolesDoc, $rolesCopy -Force -ErrorAction SilentlyContinue
    Invoke-WordJob -Root $Root -Job {
        param($word)
        $doc = NewFrom $word $sample
        $b = RunW $word 'SKW_Test.TW_BuildRoles' $rolesDoc
        Check '1.8.0: the roles test document is made with a caption number field in row 1' (($b -match 'tables=3 fields=1') -and ($b -match 'cap=Table 1\. Costs by year')) $b
        $rr = RunW $word 'SKW_Test.TW_RolesRead'
        Check '1.8.0: with no Table looks sheet the built-in roles are read' (($rr -match 'header=,center,center,yes,1 \|') -and ($rr -match 'number=,right,center,,- \|') -and ($rr -match 'short text=,center,center,,3 \|') -and ($rr -match 'long text=,left,top,, \|') -and ($rr -match 'total=,,center,yes,Total;Subtotal;Grand Total \|')) $rr
        $r = RunW $word 'SKW_Test.TW_RolesCheck'
        Check '1.8.0: Table Roles Check reads every row and cell by role and changes nothing' (($r -match '^3 table\(s\) read, 2 with rows to look at, 1 skipped\. ## fixable=2 ') -and ($r -match '7 number cell\(s\) not aligned right') -and ($r -match 'Caption 1, Header 1, Divider 2, Total 1, Body 3') -and ($r -match 'Number 7, Short text 6, Long text 2') -and ($r -match 'Skipped: its Alt Text says skip') -and ($r -match 'Header 1, Divider 0, Total 1, Body 1')) $r
        $f = RunW $word 'SKW_Test.TW_RolesFix' $rolesCopy
        Write-Output "ROLES: $f"
        $copyPart = ($f -split ' ## SOURCE ')[0]
        $srcPart = ($f -split ' ## SOURCE ')[1]
        Check '1.8.0: the fix styles a copy and says so' (($f -match '^2 table\(s\) styled in a copy, 1 skipped: Roles 1\.8 \(tables styled\)\.docx\.') -and ($f -match 'same=False') -and (Test-Path $rolesCopy)) $f
        Check '1.8.0: header and divider rows take their role' (($copyPart -match '2\.1=1/1/B') -and ($copyPart -match '3\.1=0/1/B')) $copyPart
        Check '1.8.0: short text is centered both ways, long text is top left, numbers are right and centered' (($copyPart -match '4\.1=1/1/n') -and ($copyPart -match '4\.2=0/0/n') -and ($copyPart -match '4\.3=2/1/n') -and ($copyPart -match '5\.4=2/1/n') -and ($copyPart -match '7\.4=1/1/n')) $copyPart
        Check '1.8.0: a total row is bold and its numbers stay right' (($copyPart -match '8\.1=0/1/B') -and ($copyPart -match '8\.3=2/1/B')) $copyPart
        Check '1.8.0: the caption row keeps its text and number field and repeats with the header row' (($copyPart -match 'head=Y fields=1 cap=Table 1\. Costs by year')) $copyPart
        Check '1.8.0: a table marked skip is left alone, and a table with no caption row starts at its header' (($copyPart -match '## skip 2\.2=0/0/n') -and ($copyPart -match '## plain 1\.1=1/1/B 2\.2=2/1/n 3\.1=0/1/B 3\.2=2/1/B')) $copyPart
        Check '1.8.0: the document the copy came from is not changed' (($srcPart -match '2\.1=0/0/n') -and ($srcPart -match '4\.3=0/0/n') -and ($srcPart -match 'head=N') -and ($srcPart -match '## plain 1\.1=0/0/n')) $srcPart
        $h = RunW $word 'SKW_Test.TW_RolesHere'
        $hs = RunW $word 'SKW_Test.TW_RolesHereState'
        Check '1.8.0: Apply Table Roles styles the table at the cursor and says what it read' (($h -match '^Table styled as \S.*Rows: Header 1, Divider 0, Total 1, Body 1\. Cells: Number 2, Short text 2, Long text 0\.') -and ($hs -eq '1.1=1/1/B 2.2=2/1/n 3.1=0/1/B 3.2=2/1/B')) "$h ## $hs"
        $wbk = RunW $word 'SKW_Test.TW_MacroLooks' $macroStd
        Write-Output "MACROLOOKS: $wbk"
        Check '1.9.1: the macros'' own looks are read from the app''s workbook: number cells right, short text centered' (($wbk -match '^app=True ## ') -and ($wbk -match 'same=False') -and ($wbk -match 'skipped: Roles 1\.8 \(tables styled\) 2\.docx\.') -and ($wbk -match '4\.1=1/1/n') -and ($wbk -match '4\.3=2/1/n') -and ($wbk -match '5\.4=2/1/n')) $wbk
        Check '1.9.1: a kept style inside a cell is left as it is, and the rest of the cell takes the body tag style' (($wbk -match 'p1=PE Table Text') -and ($wbk -match 'p2=List Bullet')) $wbk
        Check '1.9.1: a merged row that starts with Note takes the note look' ($wbk -match 'note=PE Table Note') $wbk
        Check '1.9.1: the caption row takes its tab stop, and captions outside tables take their alignment and tab stops' (($wbk -match 'cap tabs=1@72') -and ($wbk -match 'fig align=1 tabs=2@36,90') -and ($wbk -match '1 caption\(s\) outside tables set')) $wbk
        $pg = RunW $word 'SKW_Test.TW_Progress'
        Write-Output "PROGRESS: $pg"
        Check '1.8.1: the progress window names the tool and the item it is on' ($pg -match 'first: Progress test \| Paragraph 1 of 200 \| fill=[01] \| Running 0 s') $pg
        Check '1.8.1: the bar and the percent follow a counted loop' ($pg -match 'half: Progress test \| Paragraph 100 of 200 \| fill=50 \| Running \d+ s\s+\|\s+50%') $pg
        Check '1.8.1: a status that says 3 of 4 moves the bar too' (($pg -match 'status: Progress test \| Reading table 3 of 4\.\.\. \| fill=75 \|') -and ($pg -match 'line: Progress test \| Reading table 3 of 4\.\.\. \| 75%')) $pg
        Check '1.8.1: a phase with no count shows a full amber bar, and the window closes when the tool ends' (($pg -match 'phase: Progress test \| Saving \| fill=100 \|') -and ($pg -match 'after: \(no window\)')) $pg
        $ps = RunW $word 'SKW_Test.TW_ProgressSet'
        Check '1.8.1: a set shows the check it is on and the percent of the whole set, with no window while tests run' (($ps -match '^2 check\(s\) run') -and ($ps -match 'Mini set: Tables two \(2 of 2\) \| Reading table 3 of 3\.\.\. \| 100%') -and ($ps -match '\(no window\)$')) $ps
        $rf = RunW $word 'SKW_Test.TW_ReportsFolder' $reportsDir
        Write-Output "REPORTS: $rf"
        Check '1.8.1: the folder set from the menu or admin is the one the tools read' ($rf -match ('^tools read=' + [regex]::Escape($reportsDir) + ' ##')) $rf
        Check '1.8.1: a report is saved there, named for the report, the file and the time' (($rf -match 'saved=Table Roles Check - Roles 1\.8 - \d{4}-\d\d-\d\d \d{4}\.docx in=') -and ($rf -match 'exists=True clean=True')) $rf
        Check '1.8.1: a set report is saved there too' ($rf -match ('## set=Mini set - Roles 1\.8 - \d{4}-\d\d-\d\d \d{4}\.docx in=' + [regex]::Escape($reportsDir))) $rf
        Check '1.8.1: with no folder chosen a report opens and is not saved' ($rf -match 'cleared: folder=\[\] path=\[\]$') $rf
        $du = RunW $word 'SKW_Test.TW_DeleteUnused'
        Write-Output "DELUNUSED: $du"
        Check '1.8.1: Delete Unused Styles lists custom styles to delete and built-in styles to hide, and changes nothing' (($du -match '^\d+ custom style\(s\) to delete, \d+ built-in style\(s\) to hide') -and ($du -match 'fixable>0=True') -and ($du -match 'ZZ Unused B \| Custom \| Paragraph \| Delete') -and ($du -match 'ZZ Unused A \| Custom \| Paragraph \| Kept for now') -and ($du -match 'Intense Quote \| Built-in \| [^|]+ \| Hide from the Styles pane') -and ($du -match 'before: ZZ Unused A=shown ZZ Unused B=shown')) $du
        Check '1.8.1: it deletes unused custom styles, the style one was based on too, and keeps a style in use' (($du -match 'after: ZZ Unused A=gone ZZ Unused B=gone ZZ In Use=shown')) $du
        Check '1.8.1: an unused built-in style is hidden; one in use, Normal and Heading 1 stay' (($du -match 'Intense Quote=hidden Title=shown Normal=shown Heading 1=shown') -and ($du -match 'Deleted \d+ unused custom style\(s\) and hid \d+ unused built-in style\(s\)')) $du
        $ap = RunW $word 'SKW_Test.TW_AppStandards' $appStd
        Write-Output "APPSTD: $ap"
        Check '1.9.0: the tools read the Stationkeeper app''s workbook: its table types, its settings and its changed date' ($ap -match '^app=True types=4 first=std font=Arial changed=True ##') $ap
        Check '1.9.0: the check says the looks come from the Global Standards and names the styles it will make' (($ap -match 'The looks come from the Table looks sheet of the Global Standards \(Company Standards \(app format 2\)\.xlsx changed \d{4}') -and ($ap -match 'made from the Global Standards: [^.]*PE Table Header')) $ap
        Check '1.9.0: each row takes its look: tag style, fill and font color' (($ap -match 'head=PE Table Header\|64381F\|FFFFFF') -and ($ap -match 'div=PE Table Subhead\|D9D9D9') -and ($ap -match 'note=PE Table Note') -and ($ap -match 'sub=PE Table Subtotal')) $ap
        Check '1.9.0: a tag style the document lacks is made from the look' (($ap -match 'style=Arial\|9\|-?1\|2') -and ($ap -match 'body=PE Table Text\|Arial\|9\|0')) $ap
        Check '1.9.0: a total row takes its fill and its heavier top edge; body cells take the inside edges' (($ap -match 'total=PE Table Total\|F7EEE8\|top=1/12/64381F') -and ($ap -match 'bodyedge=1/4/DBA98E')) $ap
        Check '1.9.0: cell margins, table alignment and repeating rows come from the table type and the looks' (($ap -match 'pad=2/5 tblalign=1') -and ($ap -match 'rep2=-?1|rep2=True')) $ap
        Check '1.9.0: the caption row keeps its text and number field, and the source document is not changed' (($ap -match 'cap=PE Table Caption\|Table 1\. Costs by year\|fields=1') -and ($ap -match 'same=False') -and ($ap -match '## source head=Normal$')) $ap
        $as = RunW $word 'SKW_Test.TW_Assign' $appStd
        Write-Output "ASSIGN: $as"
        Check '1.9.0: the first fix suggests the roles, styles the rows and marks the table assigned' (($as -match '^here: Table styled as std \(roles suggested; the table is now assigned\)') -and ($as -match '## r=PE Table Header,PE Table Text,PE Table Subtotal')) $as
        Check '1.9.0: Assign Table Role sets the selected row' ($as -match '## set: 1 row\(s\) set to total\. Rows: Header 1, Divider 0, Total 2, Body 0\.') $as
        Check '1.9.0: an assigned table is read from its styles: a hand-set row and a row whose words changed keep their roles' (($as -match '## again: Table styled as std \(its rows were read from their styles\)') -and ($as -match '## kept=PE Table Total,PE Table Subtotal')) $as
        Check '1.9.0: the check names a row with no role and says which tables are assigned' (($as -match 'row 4 has no role \(its style is normal\), read as body') -and ($as -match '1 table\(s\) are assigned') -and ($as -match '\| std, assigned \|')) $as
        Check '1.9.0: Suggest again forgets the roles and reads the table afresh' (($as -match '## suggest: The table was read afresh and is assigned again') -and ($as -match '## fresh=PE Table Text,PE Table Text,PE Table Text')) $as
        Check '1.9.0: Show Table Roles opens the style area and closes it again' (($as -match 'show: Each row''s style shows width>0=True') -and ($as -match 'hide: Roles are hidden again\. width=0$')) $as
        [void](RunW $word 'SKW_Test.TW_RolesClose')
        # 12c. 1.10.0, one source in 1.11.0: the quick tools read the app's Global Standards workbook and nothing else.
        $qb = RunW $word 'SKW_Test.TW_QuickBuild' $quickDoc
        Write-Output "QUICKBUILD: $qb"
        Check '1.10.0: the quick test document is made with caption fields and a cross-reference' (($qb -match 'saved=Quick 1\.10\.docx tables=2') -and ($qb -match 'capA=Table 0-1>Costs by year\. Shows the U\.S\. total\.') -and ($qb -match 'ref=Figure 0\.2$')) $qb
        $qt = RunW $word 'SKW_Test.TW_QuickTable' "$quickT|$quickStd"
        Write-Output "QUICKTABLE: $qt"
        Check '1.11.0: Quick Table Format reads every table against the Global Standards workbook and changes nothing' (($qt -match '^2 table\(s\) read, 2 to set, 0 skipped\. ## fixable=2 ') -and ($qt -match 'Every value comes from the Global Standards \(Global Standards \(quick\)\.xlsx changed \d{4}') -and ($qt -match 'Header row: AA Table Head L1\. Body rows: AA Table Body\. Cell margins: top 2 pt, bottom 2 pt, left 7\.2 pt, right 7\.2 pt') -and ($qt -match '2 header paragraph\(s\) not in AA Table Head L1') -and ($qt -match '## source A: cap=Normal head=Normal')) $qt
        Check '1.10.0: the header row is row 2 under a caption row and row 1 without one; the caption row is left alone' (($qt -match 'A: cap=Normal head=AA Table Head L1 body=AA Table Body,') -and ($qt -match 'B: cap=AA Table Head L1 head=AA Table Head L1 body=AA Table Body,')) $qt
        Check '1.11.0: body rows take the body look''s Tag style, a style on the keep look stays, and the table type''s cell margins are set' (($qt -match 'A: [^#]*body=AA Table Body,AA Table Bullet L1, pad=2\.00/2\.00/7\.20/7\.20') -and ($qt -match '2 table\(s\) set in a copy, 0 skipped: Quick 1\.10 \(tables\)\.docx') -and ($qt -match 'same=False')) $qt
        $qc = RunW $word 'SKW_Test.TW_QuickCaption' "$quickC|$quickStd"
        Write-Output "QUICKCAPTION: $qc"
        Check '1.11.0: Quick Caption Format reads each caption against its Captions row, as title and action caption' (($qc -match '^3 caption\(s\) read, 2 with an action caption, 3 to set, 0 to look at\. ## fixable=3 ') -and ($qc -match 'Table \(body\): style AA Caption-Table, after the number "\[tab\]", action caption AA Caption-Action') -and ($qc -match 'Costs by year \| Shows the U\.S\. total\. \|') -and ($qc -match 'Design vs\. build \| Build wins\. \|') -and ($qc -match 'Ground segment \|  \|')) $qc
        Check '1.10.0: the period goes with the action caption, and the title keeps the caption style alone' (($qc -match 'capA=AA Caption-Table title=Default Paragraph Font period=AA Caption-Action end=AA Caption-Action') -and ($qc -match 'fig2=AA Caption-Figure\|vs=Default Paragraph Font\|period=AA Caption-Action\|end=AA Caption-Action')) $qc
        Check '1.10.0: a caption with no period has no action caption, and the source document is not changed' (($qc -match 'fig1=AA Caption-Figure\|Default Paragraph Font') -and ($qc -match '## source capA=Normal period=Default Paragraph Font') -and ($qc -match 'same=False')) $qc
        Check '1.11.0: what follows the number is the Captions row''s After number, set without widening a cross-reference''s bookmark' (($qc -match 'The number is followed by ": ", not "\[tab\]"') -and ($qc -match 'The number is followed by " +", not "\[tab\]"') -and ($qc -match 'sepF1=Figure 1>Ground segment \{SEQ') -and ($qc -match 'bm=Figure 0\.2 tabsA=')) $qc
        Check '1.10.1: a tab stop set by hand on a caption gives way to the style''s tab stop' ($qc -match 'tabsA=1@72 tabsF2=1@72 ##') $qc
        $qn = RunW $word 'SKW_Test.TW_QuickNumber' "$quickStd|$quickN"
        Write-Output "QUICKNUMBER: $qn"
        Check '1.11.0: Caption Numbering Check reads the Captions sheet: a missing heading number, the wrong sequence name, a wrong separator, a typed number' (($qn -match '^3 caption number\(s\) read: 2 do not follow the rule, 1 typed, 0 to look at\. ## fixable=3 saved=True ') -and ($qn -match 'Table \(body\): the number of heading level 1, then "-", then a count that restarts under that heading, counted as Table; Table \(appendix\): the number of heading level 7[^;]*counted as TableApp') -and ($qn -match 'No heading number; Does not restart under the heading') -and ($qn -match 'Counts as Table, not Figure; Separator is "\.", not "-"') -and ($qn -match 'Number 2-1 is typed') -and ($qn -match '1 cross-reference\(s\) point at a caption the fix would change')) $qn
        Check '1.10.0: the fix repairs the field codes in a copy and leaves caption text alone' (($qn -match 'F1=Figure 0-1: Ground segment \{STYLEREF 1 \\s\}\{SEQ Figure \\\* ARABIC \\s 1\}') -and ($qn -match 'F2=Figure 0-2  Design vs\. build\. Build wins\. \{STYLEREF 1 \\s\}\{SEQ Figure \\\* ARABIC \\s 1\}') -and ($qn -match 'A=Table 0-1>Costs by year\. Shows the U\.S\. total\. \{STYLEREF 1 \\s\}\{SEQ Table \\\* ARABIC \\s 1\}')) $qn
        Check '1.10.0: a typed number becomes fields with the space before it kept, the cross-reference follows, and the source is not changed' (($qn -match 'T=Table 0-1>Staffing \{STYLEREF 1 \\s\}\{SEQ Table \\\* ARABIC \\s 1\}') -and ($qn -match 'ref=Figure 0-2 ##') -and ($qn -match '## source F1=Figure 1: Ground segment \{SEQ Figure \\\* ARABIC\}$') -and ($qn -match '2 caption number\(s\) repaired and 1 typed number\(s\) made fields in a copy')) $qn
        $qs = RunW $word 'SKW_Test.TW_QuickNumber' "$quickStdSeq|$quickS"
        Write-Output "QUICKSEQ: $qs"
        Check '1.11.0: a Captions row with no Chapter level means counted straight through: a heading number and a restart are findings' (($qs -match '^3 caption number\(s\) read: 2 do not follow the rule, 1 typed') -and ($qs -match 'Restarts under heading level 1; Has a heading number') -and ($qs -match 'counted straight through, with no heading number and no restart, counted as Table')) $qs
        Check '1.10.0: the sequential fix numbers captions straight through' (($qs -match 'A=Table 1>Costs by year\. Shows the U\.S\. total\. \{SEQ Table \\\* ARABIC\}') -and ($qs -match 'F1=Figure 1: Ground segment \{SEQ Figure \\\* ARABIC\}') -and ($qs -match 'F2=Figure 2  Design vs\. build\. Build wins\. \{SEQ Figure \\\* ARABIC\}') -and ($qs -match 'T=Table 2>Staffing \{SEQ Table \\\* ARABIC\}') -and ($qs -match 'ref=Figure 2 ##')) $qs
        $qh = RunW $word 'SKW_Test.TW_QuickHere' $quickStd
        Write-Output "QUICKHERE: $qh"
        Check '1.10.0: Quick Table Format sets the table at the cursor' (($qh -match '^table: Table set from the Global Standards \(header row 1\)') -and ($qh -match '## B: cap=AA Table Head L1 head=AA Table Head L1 body=AA Table Body, pad=2\.00/2\.00/7\.20/7\.20')) $qh
        Check '1.10.0: Quick Caption Format sets the caption at the cursor and shows its two parts' (($qh -match '## caption: Caption set from the Global Standards\.[^#]*Title: Design vs\. build / Action caption: Build wins\.') -and ($qh -match '## period=AA Caption-Action')) $qh
        Check '1.10.0: Fix Caption Number repairs the caption at the cursor, and makes a typed number fields' (($qh -match '## number: Caption number repaired\. It had: No heading number; Does not restart under the heading\.') -and ($qh -match '## F1=Figure 0-1: Ground segment \{STYLEREF 1 \\s\}\{SEQ Figure \\\* ARABIC \\s 1\}') -and ($qh -match '## typed: The typed number 2-1 is now a field') -and ($qh -match '## T=Table 0-1>Staffing \{STYLEREF 1 \\s\}\{SEQ Table \\\* ARABIC \\s 1\}')) $qh
        Check '1.10.0: a paragraph that is not a caption is left alone, with the reason' ($qh -match '## none: The paragraph at the cursor is not a caption the Captions sheet knows') $qh
        Check '1.11.0: with no Global Standards workbook chosen, every quick tool says so and changes nothing' (([regex]::Matches($qh.Substring($qh.IndexOf('## nostd:')), 'reads the Global Standards workbook and nothing else')).Count -eq 6) $qh
        [void](RunW $word 'SKW_Test.TW_QuickClose')
        # 12d. 1.12.0: headers and footers by page size, on five fictional sections.
        $hb = RunW $word 'SKW_Test.TW_HeadersBuild' $headDoc
        Write-Output "HEADBUILD: $hb"
        Check '1.12.0: the headers test document has five sections of two page sizes' (($hb -match 'saved=Headers 1\.12\.docx sections=5 kinds=Letter portrait=2\|Letter landscape=3') -and ($hb -match '\[3 linked:Old landscape header / linked:Old footer\]') -and ($hb -match 'pages=5')) $hb
        $hh = RunW $word 'SKW_Test.TW_Headers' $headCopy
        Write-Output "HEADERS: $hh"
        Check '1.12.0: Header and Footer Map lists each section''s page size, header, footer and links' (($hh -match '^5 section\(s\), 2 page size\(s\): Letter portrait \(2\), Letter landscape \(3\)\. saved=True ##') -and ($hh -match '\| 3 \| 3 \| Letter portrait \| same as previous \| Old landscape header \| same as previous \| Old footer \|[^|]*\| restarts at 7 \|')) $hh
        Check '1.12.0: the check says which sections change, which is the source, and which neighbours are unlinked first' (($hh -match '## check: 3 section\(s\) are Letter landscape: 2 would take the header and footer of section 5, 2 neighbouring header\(s\) or footer\(s\) are unlinked first') -and ($hh -match 'fixable=2') -and ($hh -match 'Section 5 is the source and is not changed') -and ($hh -match 'Keeps what it shows: it follows a section that changes')) $hh
        Check '1.12.0: every section of the page size takes the new header and footer, in a copy' (($hh -match 'copy: \[1 own:Old portrait header / own:Old footer\] \[2 own:New landscape header / own:New footer, page \d+\]') -and ($hh -match '\[4 own:New landscape header / own:New footer, page \d+\] \[5 own:New landscape header / own:New footer, page \d+\]') -and ($hh -match 'same=False')) $hh
        Check '1.12.0: a section of another page size that followed a changed one keeps what it showed' ($hh -match '\[3 own:Old landscape header / own:Old footer\]') $hh
        Check '1.12.0: no page number setting is touched and pagination is as it was; the source document is not changed' (($hh -match 'Pagination is as it was: 5 page\(s\); sections start on 1 2 3 4 5\.') -and ($hh -match 'copy: [^#]*restart3=True/7 pages=5') -and ($hh -match '## source: \[1 own:Old portrait header / own:Old footer\] \[2 own:Old landscape header / linked:Old footer\] \[3 linked:Old landscape header / linked:Old footer\] \[4 linked:Old landscape header / linked:Old footer\]')) $hh
        $hq = RunW $word 'SKW_Test.TW_HeadersQuickPart' $headCopyQ
        Write-Output "HEADQP: $hq"
        Check '1.12.0: a Quick Part that does not exist is named, and nothing changes' ($hq -match '^missing: No Quick Part named "No Such Part" was found') $hq
        Check '1.12.0: a Quick Part by name fills the header of every section of the page size; footers are left alone' (($hq -match 'copy: \[1 own:New landscape header / own:Old footer\]') -and ($hq -match '\[3 own:New landscape header / linked:Old footer\]') -and ($hq -match '\[2 own:Old landscape header / linked:Old footer\]') -and ($hq -match '\[4 own:Old landscape header / linked:Old footer\]') -and ($hq -match 'Pagination is as it was')) $hq
        # 12e. 1.13.0: chapter numbers in page numbers, and restart or continue, on four fictional sections.
        $cn = RunW $word 'SKW_Test.TW_Chapters' "$quickStd|$chapDoc|$chapOn|$chapOff"
        Write-Output "CHAPTERS: $cn"
        Check '1.13.0: the chapters test document has four sections, Heading 1 numbered, one section already with chapter numbers' ($cn -match '^saved=Chapters 1\.13\.docx sections=4 h1=1 \[1 off\] \[2 off restart1\] \[3 off restart5\] \[4 on level1 sep0\] pages=4') $cn
        Check '1.13.0: the chapter heading level and separator start from the Global Standards'' Captions sheet' (($cn -match '## default=1\|- ##') -and ($cn -match 'are the ones the Global Standards'' Captions sheet gives captions')) $cn
        Check '1.13.0: the check says which sections would take the chapter number, and changes nothing' (($cn -match '## on: 4 section\(s\): 3 would take the chapter number \(heading level 1, hyphen\)\. fixable=3 saved=True ##') -and ($cn -match '\| 4 \| 4 \| Letter portrait \| Chapter number from heading level 1, hyphen \|[^|]*\| Already right \|') -and ($cn -match 'Takes the chapter number: heading level 1, hyphen')) $cn
        Check '1.13.0: every section includes the chapter number in a copy, and the restarts are left alone' (($cn -match '3 of 4 section\(s\) now include the chapter number in their page numbers \(heading level 1, hyphen\), in a copy: Chapters 1\.13 \(on\)\.docx') -and ($cn -match 'same=False copy on: \[1 on level1 sep0\] \[2 on level1 sep0 restart1\] \[3 on level1 sep0 restart5\] \[4 on level1 sep0\] pages=4')) $cn
        Check '1.13.0: every section leaves the chapter number out in a copy' (($cn -match '## off: 4 section\(s\): 1 would lose the chapter number\. fixable=1') -and ($cn -match '1 of 4 section\(s\) no longer include the chapter number in their page numbers, in a copy: Chapters 1\.13 \(off\)\.docx') -and ($cn -match 'same=False copy off: \[1 off\] \[2 off restart1\] \[3 off restart5\] \[4 off\] pages=4')) $cn
        Check '1.13.0: a chapter heading level that is not numbered is refused with the reason, and no copy is left' (($cn -match '## level2: Heading 2 is not numbered in this document.*Nothing was changed\. fixable=0') -and ($cn -match '## level2copy: Heading 2 is not numbered in this document.*left=False')) $cn
        Check '1.13.0: the restart check finds the sections that open a chapter and the one inside a chapter' (($cn -match '## rcheck: 4 section\(s\), 3 open a chapter \(Heading 1\): 3 would change so page numbers start at 1 at each chapter and continue inside it\. fixable=3 saved=True ##') -and ($cn -match '\| 3 \| 3 \| Letter landscape \| restarts at 5 \| Continues: it is inside a chapter \|') -and ($cn -match '\| 2 \| 2 \| Letter portrait \| restarts at 1 \| Already right: it opens a chapter \|')) $cn
        Check '1.13.0: page numbers start at 1 at each chapter and continue inside it, in a copy; chapter numbers are left alone' (($cn -match '3 of 4 section\(s\) changed, in a copy: [^/]*Page numbers start at 1 at each of the 3 chapter\(s\) and continue inside it\.') -and ($cn -match 'same=False copy chapter: \[1 off restart1\] \[2 off restart1\] \[3 off\] \[4 on level1 sep0 restart1\] pages=4')) $cn
        Check '1.13.0: page numbers continue through the whole document in a copy; the first section is left alone' (($cn -match '## ccheck: 4 section\(s\): 2 would change so page numbers continue through the whole document\. fixable=2') -and ($cn -match '2 of 4 section\(s\) changed, in a copy: [^/]*Page numbers continue through the whole document\.') -and ($cn -match 'same=False copy continue: \[1 off\] \[2 off\] \[3 off\] \[4 on level1 sep0\] pages=4')) $cn
        Check '1.13.0: with no section opening a chapter the restart is refused with the reason' ($cn -match '## nochapter: No section opens with a Heading 3, so there is no chapter to restart at\..*Nothing was changed\. fixable=0') $cn
        Check '1.13.0: pagination is compared before and after each time, and the source document is not changed' ((([regex]::Matches($cn, 'Pagination is as it was: 4 page\(s\); sections start on 1 2 3 4\.')).Count -eq 4) -and ($cn -match '## source: \[1 off\] \[2 off restart1\] \[3 off restart5\] \[4 on level1 sep0\] pages=4$')) $cn
        # 12f. 1.14.0: Remap Style by what each paragraph is.
        $rk = RunW $word 'SKW_Test.TW_RemapKinds' $quickStd
        Write-Output "REMAPKINDS: $rk"
        Check '1.14.0: the remap test document: plain and bold by hand in Normal, bullets at levels 1, 2 and 4 and a number in List Paragraph, a typed bullet, a table cell' ($rk -match '^start: \[Plain one: Normal boldword=True first=False\] \[Whole bold: Normal bold=True indent=36 size=9\] \[Bullet A: List Paragraph list1\+mark\] \[Bullet B: List Paragraph list2\+mark italicword=True\] \[Bullet D: List Paragraph list4\+mark\] \[Bullet N: [^\]]*\] \[Numbered: List Paragraph list1\+mark\] \[Typed: Normal\] \[Cell: Normal\] \[Plain two: Normal\] ##') $rk
        Check '1.14.0: changing Normal alone, the check says how much bulleted text Word moved to List Paragraph' ($rk -match '## hint: [^#]*This document also has text in List Paragraph in \d+ place\(s\): the style Word gives text that is bulleted or numbered from Normal') $rk
        Check '1.14.0: the check lists each kind of paragraph as a row with what it becomes, and changes nothing' (($rk -match '\| Normal \| Not in a list \| *\| \d \| 2 \| Body Text \|') -and ($rk -match '\| List Paragraph \| Bulleted by hand \| 1 \| 1 \| \d \| List Bullet \|') -and ($rk -match '\| List Paragraph \| Bulleted by hand \| 2 \| 1 \| 1 \| List Bullet 2 \|') -and ($rk -match '\| List Paragraph \| Numbered by hand \| 1 \| 1 \| \d \| List Number \|') -and ($rk -match '## check: \d+ paragraph\(s\) would change style and \d+ would be left alone')) $rk
        Check '1.14.0: a bullet with no list style for its level, a typed bullet and a table cell are left alone, with the reason' (($rk -match '\| List Paragraph \| Bulleted by hand \| 4 \| 1 \| \d \| Left alone \| the List numbering sheet has no approved bullet row for level 4 with a Style') -and ($rk -match '\| Normal \| Typed bullet \| *\| 1 \| \d \| Left alone \| the bullet is typed text, not a list') -and ($rk -match '\| Normal \| In a table \| *\| \d \| \d \| Left alone \| Would become Body Text: tables are left alone unless this row is applied by its number')) $rk
        Check '1.14.0: applied to every row, plain paragraphs take the style, bullets and numbers take the list style for their level and keep their mark, formatting by hand stays' (($rk -match '## all: Remapped \d+ paragraph\(s\)\. Formatting by hand: kept\.') -and ($rk -match '## all: [^#]*## \[Plain one: Body Text boldword=True first=False\] \[Whole bold: Body Text bold=True indent=36 size=9\] \[Bullet A: List Bullet list1\+mark\] \[Bullet B: List Bullet 2 list\d\+mark italicword=True\] \[Bullet D: List Paragraph list4\+mark\] \[Bullet N: [^\]]*\] \[Numbered: List Number list1\+mark\] \[Typed: Normal\] \[Cell: Normal\] \[Plain two: Body Text\] ## undone')) $rk
        Check '1.14.0: a bullet applied by hand on text in Normal keeps its mark and takes the list style' (($rk -notmatch '^start: [^#]*\[Bullet N: Normal list1\+mark\]') -or ($rk -match '## all: [^#]*## [^#]*\[Bullet N: List Bullet list1\+mark\]')) $rk
        Check '1.14.0: one Ctrl+Z puts everything back' ($rk -match '## undone: \[Plain one: Normal boldword=True first=False\] \[Whole bold: Normal bold=True indent=36 size=9\] \[Bullet A: List Paragraph list1\+mark\] \[Bullet B: List Paragraph list2\+mark italicword=True\] \[Bullet D: List Paragraph list4\+mark\] \[Bullet N: [^\]]*\] \[Numbered: List Paragraph list1\+mark\] \[Typed: Normal\] \[Cell: Normal\] \[Plain two: Normal\] ##') $rk
        Check '1.14.0: one row with emphasis kept: bold stays, the indent and size take the style''s, the lists are not touched' (($rk -match '## textrow: Remapped \d+ paragraph\(s\) in the row Normal, plain, 0\. Formatting by hand: emphasis kept') -and ($rk -match '## textrow: [^#]*## \[Plain one: Body Text boldword=True first=False\] \[Whole bold: Body Text bold=True indent=0 size=[\d.]+\] \[Bullet A: List Paragraph list1\+mark\] \[Bullet B: List Paragraph list2\+mark italicword=True\] \[Bullet D: List Paragraph list4\+mark\] \[Bullet N: [^\]]*\] \[Numbered: List Paragraph list1\+mark\] \[Typed: Normal\] \[Cell: Normal\] \[Plain two: Body Text\] ## nonesel')) $rk
        Check '1.14.0: the selection only, formatting cleared: one paragraph changes and loses its bold word' (($rk -match '## nonesel: Remapped 1 paragraph\(s\) in the selection\. Formatting by hand: cleared\.') -and ($rk -match '## nonesel: [^#]*## \[Plain one: Body Text boldword=False first=False\] \[Whole bold: Normal bold=True indent=36 size=9\] \[Bullet A: List Paragraph list1\+mark\] \[Bullet B: List Paragraph list2\+mark italicword=True\] \[Bullet D: List Paragraph list4\+mark\] \[Bullet N: [^\]]*\] \[Numbered: List Paragraph list1\+mark\] \[Typed: Normal\] \[Cell: Normal\] \[Plain two: Normal\] ## listsonly')) $rk
        Check '1.14.0: with no style given for plain paragraphs, only the lists change' (($rk -match '## listsonly: Remapped [34] paragraph\(s\)') -and ($rk -match '## listsonly: [^#]*## \[Plain one: Normal boldword=True first=False\] \[Whole bold: Normal bold=True indent=36 size=9\] \[Bullet A: List Bullet list1\+mark\] \[Bullet B: List Bullet 2 list\d\+mark italicword=True\] \[Bullet D: List Paragraph list4\+mark\] \[Bullet N: [^\]]*\] \[Numbered: List Number list1\+mark\] \[Typed: Normal\] \[Cell: Normal\] \[Plain two: Normal\] ## tablerow')) $rk
        Check '1.14.0: the table row applied by itself changes the table cell only' (($rk -match '## tablerow: Remapped 1 paragraph\(s\) in the row Normal, table, 0') -and ($rk -match '## tablerow: [^#]*## \[Plain one: Normal boldword=True first=False\] \[Whole bold: Normal bold=True indent=36 size=9\] \[Bullet A: List Paragraph list1\+mark\] \[Bullet B: List Paragraph list2\+mark italicword=True\] \[Bullet D: List Paragraph list4\+mark\] \[Bullet N: [^\]]*\] \[Numbered: List Paragraph list1\+mark\] \[Typed: Normal\] \[Cell: Body Text\] \[Plain two: Normal\]$')) $rk
        # 12g. 1.15.0: the Remap Style window.
        $rf = RunW $word 'SKW_Test.TW_RemapForm' $quickStd
        Write-Output "REMAPFORM: $rf"
        Check '1.15.0: the Remap Style window wears the Stationkeeper look' ($rf -match '^brand: band=603416 line=1CB8FF title=Remap Style logo=True') $rf
        Check '1.15.0: the style to change is picked from the styles the document''s text is in' ($rf -match '## lp: from=List Paragraph of [^#]*List Paragraph,Normal[^#]* rows=4 ') $rf
        Check '1.15.0: each kind of paragraph is a row with a list of styles; bullets start on the Global Standards'' list style for their level' (($rf -match '\[Bulleted by hand, level 1 \| 1[^|]*\| List Bullet \| choices=True\]') -and ($rf -match '\[Bulleted by hand, level 2 \| 1[^|]*\| List Bullet 2 \| choices=True\]') -and ($rf -match '\[Bulleted by hand, level 4 \| 1[^|]*\| \(leave alone\) \| choices=True\]') -and ($rf -match '\[Numbered by hand, level 1 \| 1[^|]*\| List Number \| choices=True\]')) $rf
        Check '1.15.0: a bullet with no list style for its level is picked one in the window, and every bullet keeps its mark' (($rf -match '## pick: Bulleted by hand, level 4 -> List Bullet 3 ##') -and ($rf -match '## apply: Remapped 4 paragraph\(s\)\. Formatting by hand: kept\.') -and ($rf -match '## apply: [^#]*## \[Plain one: Normal boldword=True first=False\] \[Whole bold: Normal bold=True indent=36 size=[\d.]+\] \[Bullet A: List Bullet list1\+mark\] \[Bullet B: List Bullet 2 list\d\+mark italicword=True\] \[Bullet D: List Bullet 3 list\d\+mark\] \[Bullet N: Normal\] \[Numbered: List Number list1\+mark\] \[Typed: Normal\] \[Cell: Normal\] \[Plain two: Normal\] ## normal')) $rf
        Check '1.15.0: plain text, a typed bullet and a table cell are rows too; the typed bullet cannot be picked' (($rf -match '## normal: from=Normal of [^#]*\[Not in a list \| \d+  ?\(2 by hand\) \| \(leave alone\) \| choices=True\]') -and ($rf -match '\[Typed bullet \| 1[^|]*\| \(leave alone\) off \| choices=False\]') -and ($rf -match '\[In a table \| 1[^|]*\| \(leave alone\) \| choices=True\]')) $rf
        Check '1.15.0: with nothing picked, Apply changes nothing and says to pick' ($rf -match '## nopick: Pick a style in the Becomes column first\.') $rf
        Check '1.15.0: the lists show the styles the document uses; a tick adds Word''s built-in styles it has not used yet' (($rf -match '## few: no such row or style choices=(\d+) ## more: choices=(\d+) ##') -and ([int]$Matches[2] -gt [int]$Matches[1] + 20)) $rf
        Check '1.15.0: only the picked row changes: plain text takes the style with emphasis kept, the table cell and typed bullet stay' (($rf -match '## pick2: Not in a list -> Body Text ##') -and ($rf -match '## apply2: Remapped \d+ paragraph\(s\)\. Formatting by hand: emphasis kept') -and ($rf -match '## apply2: [^#]*## \[Plain one: Body Text boldword=True first=False\] \[Whole bold: Body Text bold=True indent=0 size=[\d.]+\] \[Bullet A: List Bullet list1\+mark\] \[Bullet B: List Bullet 2 list\d\+mark italicword=True\] \[Bullet D: List Bullet 3 list\d\+mark\] \[Bullet N: Body Text\] \[Numbered: List Number list1\+mark\] \[Typed: Normal\] \[Cell: Normal\] \[Plain two: Body Text\] ## undone')) $rf
        Check '1.15.0: each Apply is one Ctrl+Z' ($rf -match '## undone: \[Plain one: Normal boldword=True first=False\] \[Whole bold: Normal bold=True indent=36 size=[\d.]+\] \[Bullet A: List Paragraph list\d\+mark\] \[Bullet B: List Paragraph list\d\+mark italicword=True\] \[Bullet D: List Paragraph list\d\+mark\] \[Bullet N: Normal\] \[Numbered: List Paragraph list\d\+mark\] \[Typed: Normal\] \[Cell: Normal\] \[Plain two: Normal\]$') $rf
        # 12h. 1.16.0: an effort's standards workbook laid over the Global Standards.
        $es = RunW $word 'SKW_Test.TW_EffortStd' "$quickStd|$effStd"
        Write-Output "EFFORTSTD: $es"
        Check '1.16.0: with no effort chosen the Global Standards stand alone' ($es -match '^before=1\|- lists=6 top=2 note=\[\] ##') $es
        Check '1.16.0: the effort''s values win where it sets one, a row it adds is added, and blanks keep the Global value' (($es -match '## choose: The tools now lay Fictional Effort Formatting\.xlsx over the Global Standards for [^:]+: 2 value\(s\) changed and 1 row\(s\) added by the effort; 1 row\(s\) set for one volume were not used\.') -and ($es -match '## after=1\|\. lists=7 top=5 figure=- ##')) $es
        Check '1.16.0: every report names both workbooks' ($es -match '## std: Standards: Global Standards \(quick\)\.xlsx, with the effort''s Fictional Effort Formatting\.xlsx over it \(2 value\(s\) changed') $es
        Check '1.16.0: the Global workbook itself and a missing file are refused, and the effort already chosen stays' (($es -match '## same: That is the Global Standards workbook itself\. Nothing was changed\.') -and ($es -match '## missing: Not found: [^#]* kept=True')) $es
        Check '1.16.0: clearing the effort puts the Global Standards back alone' (($es -match '## clear: No effort''s workbook is pointed to now') -and ($es -match '## back=1\|- lists=6 path=\[\]$')) $es
        $ev = RunW $word 'SKW_Test.TW_EffortVolume' "$quickStd|$effStd"
        Write-Output "EFFORTVOLUME: $ev"
        Check '1.78.0 (D119): a row set for one volume is used in a document that says it is that volume, by its kind or its name' (($ev -match '## 2: figure=: table=\. \[[^\]]*1 row\(s\) set for Technical alone were used\] ##') -and ($ev -match '## 3: figure=: table=\. \[[^\]]*1 row\(s\) set for Technical alone were used\] ##')) $ev
        Check '1.78.0 (D119): in any other document it is not used, and going from one to the other reads it again' (($ev -match '^1: figure=- table=\. \[[^\]]*1 row\(s\) set for one volume were not used\] ##') -and ($ev -match '## 4: figure=- table=\. ') -and ($ev -match '## 1: figure=- table=\. [^#]*## $')) $ev
        # 12i. 1.17.0: capture; 1.52.0 (MC1): to the effort only, in its Stationkeeper Data folder; the workbook is never written.
        [string]$capData = Join-Path $work 'Capture effort\Stationkeeper Data'
        Remove-Item (Join-Path $work 'Capture effort') -Recurse -Force -ErrorAction SilentlyContinue
        New-Item -ItemType Directory -Force $capData | Out-Null
        $cp = RunW $word 'SKW_Test.TW_Capture' "$capStd|$quickStd|$capData"
        Write-Output "CAPTURE: $cp"
        Check '1.52.0: the styles check names the styles the effort lacks, against the list in use, and writes nothing' (($cp -match '^before: styles=1 phrases=1 headings=9 ## check: 2 style\(s\) of this document are not on the effort''s styles; 0 already are\. fixable=2') -and ($cp -match '\| ZZ Body \| paragraph \| Not there \| Captured for the effort: Type: paragraph; Based on: Normal')) $cp
        Check '1.52.0: a captured style is kept in styles_word.json with its cells, the document and the time; the workbook is not written' (($cp -match '## write: 1 style\(s\) captured for the effort\. The Stationkeeper app puts it on the effort''s list, in use at once and marked Added from Macro[^#]*No Global list is changed\.') -and ($cp -match '## row: type=Paragraph size=10 font=Arial bold=True based=Normal after=6 status=\(none\) doc=True at=True styles=1')) $cp
        Check '1.52.0: a style captured already is not captured again, and the check says so' (($cp -match '## again: Every one of those styles is already on the effort''s styles or captured\. Nothing was written\.') -and ($cp -match '## recheck: 0 style\(s\)[^#]*; 0 already are and 1 are captured already\.[^#]*## [^#]*\| ZZ Body \| paragraph \| Captured already \| Left as it is')) $cp
        Check '1.52.0: a phrase is captured for the effort with its level, instead and why; the Global list and the banned phrases tool are unchanged' (($cp -match '## phrase: "game-changing" captured for the effort as Avoid\.') -and ($cp -match '## prow: level=Avoid instead=name the change why=Vague phrases=1 tool=1')) $cp
        Check '1.52.0: a phrase captured already, or on the list in use, is not captured; another one is added to the same file' (($cp -match '## dup: "Game-Changing" is captured for the effort already\. Nothing was written\.') -and ($cp -match '## onlist: "World-Class" is already on the list in use\. Nothing was written\.') -and ($cp -match '## second: "best-in-breed" captured for the effort as Banned\.[^#]* count=2')) $cp
        Check '1.52.0: the heading numbering check says what differs from the numbering in use' (($cp -match '## hcheck: 1 heading level\(s\) are numbered differently in this document than in the heading numbering in use, and 0 are not in it\. Left out: Heading 2 \(not numbered in this document\)') -and ($cp -match '\| Heading 1 \| Differs \| Text: %1 becomes Section %1; Text at: 0?\.5 becomes 0\.75')) $cp
        Check '1.52.0: the numbering is captured in headings_word.json (0.75, as JSON writes it); the workbook keeps its own' (($cp -match '## hwrite: 1 heading level\(s\) captured for the effort\.') -and ($cp -match '## hjson: h1=True headings=9 h2=%1\.%2 book=%1( ##|$)')) $cp
        Check '1.52.0: a document of no effort, with none linked, is refused with the reason' ($cp -match '## noeffort: This document is not in a Stationkeeper effort''s folder, and no effort is linked') $cp
        # 1.71.0: the second batch of faults the pressure test found.
        $f1 = RunW $word 'SKW_Test.TW_Faults171' 'words'
        Check '1.71.0 (E28): typed captions, heading numbers, "o" bullets and file names are told from ordinary text' ($f1 -eq 'words: [Table][Figure][Table][Table][][][] ## heads=[4.1.1][2.][3][][][][][2.5] ## marks=[bullet o][][bullet o] ## files=TrueFalseFalse') $f1
        $f1 = RunW $word 'SKW_Test.TW_Faults171' 'captions'
        Check '1.71.0 (E28): Caption Audit takes a caption typed in Normal as the table''s caption, with a typed number' (($f1 -match '^captions: No caption 0, .*typed numbers 1,') -and ($f1 -notmatch 'ERROR')) $f1
        $f1 = RunW $word 'SKW_Test.TW_Faults171' 'lists'
        Check '1.71.0 (E28): Typed Lists Finder lists the number typed in a heading and an "o" with a tab' (($f1 -match '^lists: 2 typed list') -and ($f1 -match '\| Typed heading number \| .*4\.1\.1') -and ($f1 -match 'Typed bullet')) $f1
        $f1 = RunW $word 'SKW_Test.TW_Faults171' 'total'
        Check '1.71.0 (E28): a Total cell with empty lines in it is a total row; the one number not on the right is said' (($f1 -match 'Total 1') -and ($f1 -match '1 number cell\(s\) not aligned right')) $f1
        $f1 = RunW $word 'SKW_Test.TW_Faults171' 'refs'
        Check '1.71.0 (E28): "See section 1.4" with no 1.4 here is listed; the customer''s sections are not' (($f1 -match '1\|Typed\|section 1\.4\|Points nowhere$') -and ($f1 -notmatch 'ERROR')) $f1
        $f1 = RunW $word 'SKW_Test.TW_Faults171' 'tracked'
        Check '1.71.0 (E29): Typography Sweep finds double spaces in a document with tracked changes, each once' (($f1 -match 'revisions=2 ') -and ($f1 -match 'Double space 2(\D|$)')) $f1
        $f1 = RunW $word 'SKW_Test.TW_Deck171' ((Join-Path $env:TEMP 'SK deck 171.pptx') + "|$capStd")
        Write-Output "DECK171: $f1"
        Check '1.71.0 (E28): Deck Overlap Check lists the two texts over each other, once' (($f1 -match '^over=1 overlap\(s\), 0 high\.') -and ($f1 -match '\| Words 2 \| The text of Words 1 \| Medium \|')) $f1
        Check '1.71.0 (E28): alt text that is only a file name is listed, and the slides are held to the limit when there is one' (($f1 -match 'alt=1 graphic\(s\), 0 without alt text, 1 with only a file''s name\.') -and ($f1 -match 'none=3 slide\(s\); no slide limit is set .* report=False') -and ($f1 -match 'limit=3 slide\(s\) against a limit of 2: 1 over\.')) $f1
        $f1 = RunW $word 'SKW_Test.TW_Starter171' "$capStd|"
        Check '1.71.0 (E30): "starter list" is said only when no workbook gives a phrase' (($f1 -match '## book=0 ') -and ($f1 -match '## none=[1-9]')) $f1
        # 1.73.0: a theme font that is not allowed; captions typed in Normal; the zip's read-me.
        [string]$t173 = Join-Path $work 'Fixes 1.73'
        Remove-Item $t173 -Recurse -Force -ErrorAction SilentlyContinue
        New-Item -ItemType Directory -Force $t173 | Out-Null
        $tf = RunW $word 'SKW_Test.TW_ThemeFont173' "$t173|$heron"
        Write-Output "THEMEFONT173: $tf"
        $tfa = ($tf -split ' ## Arial: ')[0]; $tfn = ($tf -split ' ## Arial: ')[-1]; $tfb = ($tfn -split ' ## Arial notes: ')[-1]; $tfn = ($tfn -split ' ## Arial notes: ')[0]
        Check '1.73.0 (E39): a theme font not on the list: the audit says so and offers no fix, the places are to change by hand, and the fix changes nothing and keeps no copy' (($tfa -match 'Apply the Global template, or add the font to Fonts allowed in Stationkeeper\. The speaker notes'' own theme font is not on the Fonts allowed list \(Verdana\)[^.]*\. [^.]*Stationkeeper\. fixable=False') -and ($tfa -match '\[deck:fonts#/Slide 1/Words/Comic Sans MS in: [^\]]*Courier New, is not on the list either/False\]') -and ($tfa -match '\[deck:fonts#/[^/]+//The deck''s own theme font is not on the Fonts allowed list \(Courier New\)') -and ($tfa -notmatch '\[deck:fonts/') -and ($tfa -match 'fix=0 text run\(s\) set back to the theme font, and no copy was kept\.') -and ($tfa -match 'copy=none deck=Comic Sans MS$') -and ($tf -notmatch 'ERROR')) $tf
        Check '1.73.0 (E39): only the speaker notes'' theme font is not on the list: the slide''s text goes back, and the words name the notes and not the deck' (($tfn -match 'fixable=True') -and ($tfn -match '\[deck:fonts/Slide 1/Words/Comic Sans MS in: [^\]]*body font/True\]') -and ($tfn -match '\[deck:fonts#/Notes 1//The speaker notes'' own theme font is not on the Fonts allowed list \(Verdana\)') -and ($tfn -notmatch 'The deck''s own theme font') -and ($tfn -match 'fix=[1-9]\d* text run\(s\) set back to the theme font\. [1-9]\d* text run\(s\) left as they are\. The speaker notes'' own theme font') -and ($tfn -match 'copy=Arial deck=Comic Sans MS$')) $tf
        Check '1.73.0 (E39): a theme font on the list: the text goes back to it in the copy, and the deck is as it was' (($tfb -match 'fixable=True') -and ($tfb -match '\[deck:fonts/Slide 1/Words/Comic Sans MS in: [^\]]*body font/True\]') -and ($tfb -match 'fix=[1-9]\d* text run\(s\) set back to the theme font\. / Fixed copy: ') -and ($tfb -match 'copy=Arial deck=Comic Sans MS$')) $tf
        $ty = RunW $word 'SKW_Test.TW_Typed173' "$t173|$quickStd"
        Write-Output "TYPED173: $ty"
        Check '1.73.0: Caption Numbering Check finds captions typed in Normal, not a sentence that starts with a reference' (($ty -match '^check: 0 caption number\(s\) read: 0 do not follow the rule, 2 typed, 0 to look at\. fixable=2 saved=True') -and ($ty -notmatch 'ERROR')) $ty
        Check '1.73.0: the fix makes both numbers fields in a copy, and the document is as it was' (($ty -match '## fix: [^#]*2 typed number\(s\) made fields in a copy') -and ($ty -match '## T=Table [^#]*Kestrel parts \{STYLEREF 1 \\s\}\{SEQ Table ') -and ($ty -match '## F=Figure [^#]*New bracket \{STYLEREF 1 \\s\}\{SEQ Figure ') -and ($ty -match '## L=Table 1 lists the parts\. +##') -and ($ty -match '## source=Table 1 - Kestrel parts $')) $ty
        # 1.74.0: the small faults of open item 311.
        [string]$t174 = Join-Path $work 'Fixes 1.74'
        Remove-Item $t174 -Recurse -Force -ErrorAction SilentlyContinue
        New-Item -ItemType Directory -Force $t174 | Out-Null
        $sm = RunW $word 'SKW_Test.TW_Small174' $t174
        Write-Output "SMALL174: $sm"
        Check '1.74.0 (D71): Pre-Delivery Leftovers lists a cross-reference whose target is gone, and none while it is there' (($sm -match '^good: ') -and ((($sm -split ' ## ')[0]) -notmatch 'cross-reference') -and ($sm -match ' ## gone: [^|]*, broken cross-references 1\.') -and ($sm -match 'Broken cross-reference \| Points to bookmark KestrelPlace, which is not in the document') -and ($sm -notmatch 'ERROR at')) $sm
        Check '1.74.0 (D71): Metadata Clean Copy says it too, and the open document still shows the old words' (($sm -match ' ## copy: Saved a clean copy: [^#]*1 cross-reference in the copy is broken, so the copy can show "Error! Reference source not found\."') -and ($sm -match ' ## shows=\[The crew works from the Kestrel ground station\.\]')) $sm
        Check '1.74.0 (D42): a cross-reference fix Word stops on is said, not left out in silence' (($sm -match ' ## waits: found=\w+ stopped=False none: found=False stopped=True says= Word stopped while looking for 1 cross-reference fix, so it is not in this list\. Copy Review in Stationkeeper still has it\./ Word stopped while looking for 2 cross-reference fixes, so they are not in this list\. Copy Review in Stationkeeper still has them\./ ##')) $sm
        Check '1.74.0 (D89): text with no language set says so; the deck''s window goes right, left, below or above PowerPoint, else to the corner' ($sm -match ' ## language=No language set/fr-FR ## place=1000,0;150,100;750,400;750,10;1170,240$') $sm
        # 1.75.0: the last small faults, open item 312.
        $s75 = RunW $word 'SKW_Test.TW_Small175'
        Write-Output "SMALL175: $s75"
        Check '1.75.0 (D116): Pre-Delivery Leftovers lists 300 Stationkeeper tag rows at most, and counts them all' (($s75 -match '^leftovers: [^#]*Stationkeeper tags 305\b[^#]* rows=300 ## ') -and ($s75 -notmatch 'ERROR at')) $s75
        Check '1.75.0 (D89): the deck''s window opens as wide as the free side of the screen when that is too narrow for it, and not under its least' ($s75 -match ' ## fit=750;670;700;750;750 ## ') $s75
        Check '1.75.0 (D89): narrowed, nothing in the window reaches past its edge or over another control' (($s75 -match ' ## at 560: 560 [^#]*wrong= ## at 480: 480 [^#]*wrong= ## at 430: 430 [^#]*wrong= ## at 300: 560 [^#]*wrong=$')) $s75
        # 1.76.0: an effort's whole set (open item D70); the same cells refused and reported as the app does (B29).
        [string]$t176 = Join-Path $work 'Standards 1.76'
        Remove-Item $t176 -Recurse -Force -ErrorAction SilentlyContinue
        New-Item -ItemType Directory -Force $t176 | Out-Null
        foreach ($f in 'Wrong cells.xlsx', 'Wrong cells.txt', 'Allowed values.txt', 'Kestrel set (Global).xlsx', 'Kestrel set (effort).xlsx', 'Kestrel set (whole).xlsx') { Copy-Item (Join-Path $Root "test\fixtures\$f") (Join-Path $t176 $f) -Force }
        $es = RunW $word 'SKW_Test.TW_EffortSet176' $t176
        Write-Output "EFFORTSET176: $es"
        Check '1.76.0 (D70): an effort''s workbook laid over the Global one gives the tools exactly what the effort''s whole set gives' (($es -match ' ## rows=(\d+) of \1 global=\d+ ## off= ## ') -and ($es -notmatch 'ERROR at')) $es
        Check '1.76.0 (D70): the note says how many rows the effort took out; a report names the effort''s workbook, and nothing when there is none' (($es -match '^over none=\[\] ##') -and ($es -match '; [1-9]\d* row\(s\) taken out by the effort') -and ($es -match ' ## over=The effort''s own standards, Kestrel set \(effort\)\.xlsx, are laid over them\. A cell left empty there keeps the Global value\.') -and ($es -match ' ## looks=The looks come from [^#]*Kestrel set \(effort\)\.xlsx, are laid over them\.')) $es
        Check '1.76.0: an effort''s workbook that cannot be read is said so, never not found' ($es -match ' ## broken=The effort''s own standards, Broken_Effort_Standards\.xlsx, could not be read, so these are the Global Standards and the effort may differ\.') $es
        Check '1.76.0 (D70): the tools'' boxes hold the effort''s own font and size, and nothing of a style it took out' ($es -match ' ## body font=Georgia\|effort size=10\.5\|effort old=\[\]$') $es
        $wc = RunW $word 'SKW_Test.TW_WrongCells176' $t176
        Write-Output "WRONGCELLS176: $wc"
        Check '1.76.0 (B29): Check This Workbook names the same cells as the app, in the same words, and changes nothing' (($wc -match ' same=True ## app=(\d+) macros=\1 missing= ## ') -and ($wc -notmatch 'ERROR')) $wc
        $rf = RunW $word 'SKW_Test.TW_Refuses176' $t176
        Write-Output "REFUSES176: $rf"
        Check '1.76.0 (B29): a new workbook''s Allowed values tab and each column''s rule and message are the app''s' (([regex]::Matches($rf, 'head=Tab\|Column\|What it accepts\|Word 1 about=True rows=[1-9]\d+ columns=[1-9]\d+ off= ').Count -eq 2) -and ($rf -notmatch 'ERROR at')) $rf
        Check '1.76.0 (B29): Excel keeps a value the column accepts and refuses the rest' ([regex]::Matches($rf, ' Size \(pt\):yes,no,no,yes, Bold:yes,no, Alignment:yes,no,').Count -eq 2) $rf
        # 1.77.0 (NC-2): people's names, the rules against the app's own answers.
        foreach ($f in 'Names lists.txt', 'Names cases.txt') { Copy-Item (Join-Path $Root "test\fixtures\$f") (Join-Path $t176 $f) -Force }
        $nr = RunW $word 'SKW_Test.TW_NameRules177' $t176
        Write-Output "NAMERULES177: $nr"
        Check '1.77.0 (NC-2): the word lists and the places and reasons for 20 made-up cases are the app''s' ($nr -match '^lists=8 off= ## cases=20 off=$') $nr
        $sw = RunW $word 'SKW_Test.TW_SameWords174' $t174
        Write-Output "SAMEWORDS174: $sw"
        Check '1.74.0 (D42): two choices with the same words both have a comment, also when the first one''s has a reply' (($sw -match '^first: 2 choice\(s\)[^#]* n=2 ## again: 2 choice\(s\)[^#]* at=(\[1\]\[3\]|\[3\]\[1\])$')) $sw
        # The Heron list with Times New Roman for Georgia: PowerPoint keeps it in a complex script slot, and Georgia in neither slot.
        [string]$slot = Join-Path $t174 'Heron slot fonts.xlsx'
        Copy-Item $heron $slot -Force
        Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem
        $sz = [IO.Compression.ZipFile]::Open($slot, 'Update')
        foreach ($en in @($sz.Entries | Where-Object { $_.FullName -match '^xl/(sharedStrings|worksheets/sheet\d+)\.xml$' })) {
            $rd = New-Object IO.StreamReader($en.Open()); $tx = $rd.ReadToEnd(); $rd.Dispose()
            if ($tx -cmatch 'Georgia') { $nm = $en.FullName; $en.Delete(); $wr = New-Object IO.StreamWriter($sz.CreateEntry($nm).Open()); $wr.Write($tx.Replace('Georgia', 'Times New Roman')); $wr.Dispose() }
        }
        $sz.Dispose()
        $sf = RunW $word 'SKW_Test.TW_SlotFont174' $slot
        Write-Output "SLOTFONT174: $sf"
        $sfn = [regex]::Escape(([regex]::Match($sf, '^font=(.+?) held=True ## ').Groups[1].Value))
        Check '1.74.0 (D72): an allowed font used only in a complex script (or East Asian) slot is Allowed, not Listed only' (($sfn.Length -gt 0) -and ($sf -match "(?<!Not a)(?<!Not )Allowed \| $sfn \| [1-9]") -and ($sf -notmatch "Listed only \| $sfn ") -and ($sf -notmatch 'ERROR')) $sf
        $asp = RunW $word 'SKW_Test.TW_AsShipped152'
        Write-Output "ASSHIPPED: $asp"
        Check '1.52.0 (his card 2026-12-20 17:34 MT): a row still holding an earlier release''s title or category takes this release''s; one changed by hand stays' (($asp -match '## SKW_Utils\.ConvertToTeamList=Apply List Styles/Technical Edit') -and ($asp -match '## SKW_Text\.TypographySweep=Typography Sweep/Technical Edit') -and ($asp -match '## SKW_Layout\.KeepWithNextAudit=Pagination Check/Layout') -and ($asp -match '## SKW_Utils\.FitAllTables=Fit Tables \(ours\)/Tables') -and ($asp -match '## SKW_Lists\.TypedListsFinder=Typed Lists Finder/Our lists')) $asp
        Check '1.67.0 (his words 2026-12-24): a template that has Fix Numbers under Fields shows Update Field Codes under Field Codes, and the references under Cross-references' (($asp -match '## SKW_Numbers\.FixNumbers=Update Field Codes/Field Codes') -and ($asp -match '## SKW_Fields\.FindBrokenReferences=Find Broken References/Cross-references') -and ($asp -match '## SKW_Fields\.FieldCodeReport=Field Code Report/Field Codes')) $asp
        Check '1.71.0 (his card 2026-12-27, "Yes, all five"): a template that saved Remove Unused Custom Styles and the four Work PC proofs loses all five rows and the empty category' (($asp -match '^saved: ') -and ($asp -notmatch 'old row still there') -and ($asp -notmatch '\[Work PC proofs\]')) $asp
        Check '1.67.0 (his card 2026-12-24): Safe Update All Fields leaves the menu, and a pin on it is a pin on Update Field Codes' (($asp -notmatch 'retired row still there') -and ($asp -match '## pins=False,True,False,False ##')) $asp
        Check '1.52.0: Lists and Text go once no row uses them; a category of the admin''s own stays' (($asp -match '## cats:[^#]*\[Our lists\]') -and ($asp -notmatch '## cats:[^#]*\[(Lists|Text)\]') -and ($asp -match '\[Technical Edit\]')) $asp
        # 12j. 1.18.0: add rows to the table at the cursor.
        $ar = RunW $word 'SKW_Test.TW_AddRows'
        Write-Output "ADDROWS: $ar"
        Check '1.18.0: outside a table, or with a number that is not 1 to 500, nothing is changed' (($ar -match '^outside: Click in a table first\. Nothing was changed\.') -and ($ar -match '## bad: Type a number of rows from 1 to 500\. Nothing was changed\. rows=3')) $ar
        Check '1.18.0: rows are added at the end, empty, with the look of the last row, and the message counts before and after' (($ar -match '## end: 4 row\(s\) added at the end of the table\. The table had 3 row\(s\) and now has 7\.') -and ($ar -match 'rows=7 cols=3 last=\[\] italic=True third=Body two')) $ar
        Check '1.18.0: one Ctrl+Z takes the added rows back out' ($ar -match '## undone: rows=3 ##') $ar
        Check '1.18.0: rows are added below the row the cursor is in, with that row''s look' (($ar -match '## below: 2 row\(s\) added below row 1\. The table had 3 row\(s\) and now has 5\.') -and ($ar -match 'rows=5 second=\[\] bold=True fourth=Body one')) $ar
        # 12k. 1.19.0: Style Cross-References (the style's name from the capture workbook's Settings sheet).
        $xr = RunW $word 'SKW_Test.TW_Xref' $capStd
        Write-Output "XREF: $xr"
        Check '1.19.0: the cross-reference style is named on the Global Standards'' Settings sheet' ($xr -match '^name=ZZ Xref start: \[REF Scope \| [^|]+ \| M\] \[PAGEREF \d+ \| [^|]+ \| \]') $xr
        Check '1.19.0: the check counts the cross-references outside the table of contents and says what the fix does' (($xr -match '## check: 2 cross-reference\(s\): 2 are not in ZZ Xref, or would lose it when fields update\. fixable=2') -and ($xr -match '\| Text or number \| Scope \| [^|]+\| No \| Takes ZZ Xref; set to hold it when fields update') -and ($xr -match '\| Page number \| \d+ \|')) $xr
        Check '1.19.0: every cross-reference takes the style and is set to keep it; the table of contents is left alone' (($xr -match '## apply: 2 of 2 cross-reference\(s\) set to ZZ Xref') -and ($xr -match '## apply: [^#]*## \[REF Scope \| ZZ Xref \| C\] \[PAGEREF \d+ \| ZZ Xref \| C\]( \[PAGEREF \d+ \| (?!ZZ Xref)[^|]+ \| [^\]]*\])* ## undone')) $xr
        Check '1.19.0: one Ctrl+Z puts the cross-references back' ($xr -match '## undone: \[REF Scope \| (?!ZZ Xref)[^|]+ \| M\] \[PAGEREF \d+ \| (?!ZZ Xref)[^|]+ \| \]') $xr
        Check '1.19.0: the style holds when the fields update and the text changes' (($xr -match '## updated: \[REF Scope and limits \| ZZ Xref \| C\] \[PAGEREF \d+ \| ZZ Xref \| C\]') -and ($xr -match '## recheck: 2 cross-reference\(s\): 0 are not in ZZ Xref')) $xr
        Check '1.19.0: a paragraph style and a style the document lacks are refused with the reason' (($xr -match '## para: Heading 1 is a paragraph style\.') -and ($xr -match '## missing: The style No Such Style is not in this document\.')) $xr
        # 12k2. 1.35.0 (app 4.194.0, FU2): Acronym Quick Check counts first use from the first Heading 1, as the app does.
        $fu = RunW $word 'SKW_Test.TW_FirstUse135'
        Write-Output "FIRSTUSE135: $fu"
        Check '1.35.0: the cover and a caption spelling out KGS and KPO do not count: both are not spelled out at first use in running text' (($fu -match '\| KGS \| \d+ \| \d+ \| No') -and ($fu -match '\| KPO \| \d+ \| \d+ \| No') -and ($fu -notmatch 'ERROR')) $fu
        Check '1.35.0: a term spelled out at its first use in the running text is Yes, and the report says where it counted from' (($fu -match '\| QRV \| 2 \| \d+ \| Yes') -and ($fu -match 'counted from "Introduction"')) $fu
        # 12k3. 1.38.0 (M-CF, app 4.204.0 CF-A and 4.206.0 FL-A): a term cell read as the app reads it; Quick Check leaves out the document's own list tables.
        $tf = RunW $word 'SKW_Test.TW_TermForms138'
        Write-Output "TERMFORMS138: $tf"
        Check '1.38.0: DEV (Dev) and every separator with the same letters give the forms of one term' ($tf -match ([regex]::Escape('[DEV (Dev)=DEV+Dev][DEV/Dev=DEV+Dev][PoP / POP=PoP+POP][DEV, Dev=DEV+Dev][DEV; Dev=DEV+Dev][DEV or Dev=DEV+Dev][DEV\nDev=DEV+Dev][TT&C/TTC=TT&C+TTC][Inc/Inc.=Inc+Inc.]'))) $tf
        Check '1.38.0: A/C, C2/C4, CDRL/CDRLs, S/S, a long form and C(3) stay one term as typed' ($tf -match ([regex]::Escape('[A/C=A/C][C2/C4=C2/C4][CDRL/CDRLs=CDRL/CDRLs][S/S=S/S][Statement of Work (SOW)=Statement of Work (SOW)][C(3)=C(3)][Telemetry, Tracking, and Command=Telemetry, Tracking, and Command]'))) $tf
        Check '1.38.0: every form of a cell gets its meaning; a form already listed keeps its own' ($tf -match '## dict: DEV=Development Dev=Development n=2') $tf
        Check '1.38.0: a list table is told by its top row as the app tells it (Unit Price and Terms are not lists)' ($tf -match '## heads=YYYYYNNNNNY$') $tf
        $fl = RunW $word 'SKW_Test.TW_FrontLists138'
        Write-Output "FRONTLISTS138: $fl"
        Check '1.38.0: terms only in the Acronyms and Units tables are not listed; a table of other words still is' (($fl -notmatch '\| QZVF \|') -and ($fl -notmatch '\| XRBU \|') -and ($fl -match '\| PLVX \|') -and ($fl -match '\| MNWQ \|') -and ($fl -notmatch 'ERROR')) $fl
        Check '1.38.0: a term in the list table counts only its uses in the text, and the report says what it left out' (($fl -match '\| KTRS \| 2 \|') -and ($fl -match "3 place\(s\) in the document's own list tables")) $fl
        # 12k4. 1.39.0 (app 4.210.0): Quick Check finds mixed-case terms (ConMon, DevSecOps, DoD, PoP), not ordinary joined words or names.
        $mx = RunW $word 'SKW_Test.TW_Mixed139'
        Write-Output "MIXED139: $mx"
        Check '1.39.0: the word rule takes ConMon, DevSecOps, PoP, SoW and FedRAMP and leaves PowerPoint, McKay, ThE and DOD' ($mx -match '^words: TrueTrueTrueTrueTrueFalseFalseFalseFalse') $mx
        Check '1.39.0: Quick Check lists ConMon twice, spelled out at its first use, and DevSecOps, DoD and PoP' (($mx -match '\| ConMon \| 2 \| \d+ \| Yes') -and ($mx -match '\| DevSecOps \| 1 \|') -and ($mx -match '\| DoD \| 1 \|') -and ($mx -match '\| PoP \| 1 \|') -and ($mx -notmatch 'ERROR')) $mx
        Check '1.39.0: the hyphen rule takes No-Op and Wi-Fi and leaves Re-Do, Co-Op and Pre-Bid' ($mx -match ' hy: TrueTrueFalseFalseFalse') $mx
        Check '1.39.0: Quick Check lists No-Op and Wi-Fi, not Re-Do or Co-Op' (($mx -match '\| No-Op \| 1 \|') -and ($mx -match '\| Wi-Fi \| 1 \|') -and ($mx -notmatch '\| (Re-Do|Co-Op) \|')) $mx
        Check '1.39.0: PowerPoint, JavaScript, McKay, DeVos and ThE are not listed' (($mx -notmatch '\| (PowerPoint|JavaScript|McKay|DeVos|ThE) \|')) $mx
        # 12k5. 1.40.0 (app 4.211.0, the first-use golden test): plurals are uses, the earliest first use is kept, Find takes Word's own characters.
        $pl = RunW $word 'SKW_Test.TW_Plural140'
        Write-Output "PLURAL140: $pl"
        Check '1.40.0: the app edits find Word line breaks, non-breaking hyphens and tabs' ($pl -match '^find: a\^lb\^~c\^td\^\^e') $pl
        Check '1.40.0: KRFPs before the spelled-out KRFP is its first use, not spelled out there; all three are uses' (($pl -match '\| KRFP \| 3 \| \d+ \| No \(spelled out later\)') -and ($pl -notmatch 'ERROR')) $pl
        Check '1.40.0: Statements of Work (KSOWs) spells KSOW out at its first use' (($pl -match '\| KSOW \| 2 \| \d+ \| Yes') -and ($pl -notmatch '\| KRFPs \|') -and ($pl -notmatch '\| KSOWs \|')) $pl
        # 12l. 1.20.0: Stationkeeper Admins: one menu, the admin tools hidden from a person not on the workbook's list.
        $ad = RunW $word 'SKW_Test.TW_Admin' "$capStd|$admStd"
        Write-Output "ADMIN: $ad"
        Check '1.20.0: with no Stationkeeper Admins list the admin tools show for everyone, and the menu says so' (($ad -match '^nolist: admin=True hide=\[\] note=The Global Standards have no Stationkeeper Admins list yet') -and ($ad -match '^nolist: [^#]*menu\{rows=\d+ capture=3 line=Global Standards: Global Standards \(capture\)\.xlsx \(no admin list yet\)\}')) $ad
        Check '1.20.0: a person not on the list does not see the three Capture tools; the rest of the menu is unchanged' (($ad -match '^nolist: [^#]*menu\{rows=(\d+) capture=3') -and ([int]$Matches[1] -gt 3) -and ($ad -match ('## other: admin=False hide=\[\|SKW_Capture\.CaptureStyles\|SKW_Capture\.CaptureBannedPhrase\|SKW_Capture\.CaptureHeadingNumbering\|\] note=You are not listed as a Stationkeeper Admin\.[^#]*menu\{rows=' + ([int]$Matches[1] - 3) + ' capture=0 line=Global Standards: Global Standards \(admins\)\.xlsx\}'))) $ad
        Check '1.20.0: run another way, each admin tool refuses a person not listed and writes nothing' ($ad -match '## refused: phrase=You are not listed as a Stationkeeper Admin\.[^#]*Nothing was written\. styles=You are not listed as a Stationkeeper Admin\.[^#]*Nothing was written\. heads=You are not listed as a Stationkeeper Admin\.') $ad
        Check '1.20.0: a listed person (name matched without regard to case) sees the admin tools, and the list is kept so the menu does not read the workbook again' (($ad -match '## listed: admin=True hide=\[\] note=You are listed as a Stationkeeper Admin\.[^#]*menu\{rows=\d+ capture=3 line=Global Standards: Global Standards \(admins\)\.xlsx \(you are an admin\)\}') -and ($ad -match '## kept=True')) $ad
        # 12n. 1.22.0: a workbook says what it is on its Read me tab; Check This Workbook.
        [string]$kinds = Join-Path $work 'Kinds'
        New-Item -ItemType Directory -Force $kinds | Out-Null
        foreach ($f in 'Global Standards (quick).xlsx', 'Team book.xlsx', 'Kestrel Effort Standards.xlsx', 'Osprey standards.xlsx', 'Standards with problems.xlsx') { Copy-Item (Join-Path $Root "test\fixtures\$f") (Join-Path $kinds $f) -Force }
        $kd = RunW $word 'SKW_Test.TW_Kinds' $kinds
        Write-Output "KINDS: $kd"
        Check '1.22.0: a workbook with no Read me line is chosen as before, and the message says it does not say what it is yet' (($kd -match '^older: The tools now use Global Standards \(quick\)\.xlsx for ') -and ($kd -match 'It does not say what it is yet \(no line "This workbook is" on a Read me tab\)\. It is read as before\.[^#]* kind=\[\] ##') -and ($kd -notmatch 'ERROR')) $kd
        Check '1.22.0: a workbook that says Effort Standards or Program Standards is refused as the Global Standards, and the one in use stays' (($kd -match '## effort as global: That workbook says it is an Effort Standards workbook \(the line "This workbook is" on its Read me tab\)\. Nothing was changed\.[^#]* kept=True') -and ($kd -match '## program as global: That workbook says it is a Program Standards workbook[^#]* kept=True')) ''
        Check '1.22.0: a workbook that says Global Standards is refused as an effort''s' ($kd -match '## global as effort: That workbook says it is a Global Standards workbook[^#]*Nothing was changed\.[^#]* kept=\[\]') ''
        Check '1.22.0: an Effort Standards workbook is laid over the Global Standards, named for what it says and whose it is' (($kd -match '## effort: The tools now lay Kestrel Effort Standards\.xlsx over the Global Standards[^#]*Where the effort sets a value it wins\.[^#]*Its Read me tab says it is an Effort Standards workbook and that it belongs to Kestrel\.') -and ($kd -match 'word=effort kind=\[Effort Standards\] owner=\[Kestrel\] std=Standards: Global Standards \(quick\)\.xlsx, with the effort''s Kestrel Effort Standards\.xlsx over it')) ''
        Check '1.22.0: a program''s workbook is read whatever its file is called, the line may sit in one cell, and the menu and the reports say program' (($kd -match '## program: The tools now lay Osprey standards\.xlsx over the Global Standards[^#]*Where the program sets a value it wins\.[^#]*a Program Standards workbook and that it belongs to Osprey Program\.') -and ($kd -match 'word=program kind=\[Program Standards\] owner=\[Osprey Program\] std=Standards: Global Standards \(quick\)\.xlsx, with the program''s Osprey standards\.xlsx over it') -and ($kd -match '## clear: [^#]* word=\[\] ##')) ''
        Check '1.22.0: a workbook that says Global Standards is chosen and the message says so; file names of both ages are known' (($kd -match '## says global: The tools now use Team book\.xlsx[^#]*Its Read me tab says it is the Global Standards\. kind=\[Global Standards\]') -and ($kd -match '## names: Global Standards\|Effort Standards\|Effort Standards\|Program Standards\|\|( ##|$)')) ''
        Check '1.34.0 (B30): a workbook named with underscores is known by its name, and New Workbook names an effort''s and a program''s that way' ($kd -match '## names134: Effort Standards\|Program Standards\|Kestrel_Effort_Standards\.xlsx\|Osprey Two_Program_Standards\.xlsx\|Global Standards\.xlsx\|\|') ''
        $cb = RunW $word 'SKW_Test.TW_CheckBook' $kinds
        Write-Output "CHECKBOOK: $cb"
        Check '1.22.0: Check This Workbook counts the problems and notes and only reads the workbook' (($cb -match '^problems: Standards with problems\.xlsx: 7 problem\(s\), 3 note\(s\)\. Each problem names its tab, its rows and what to do\. Tabs of your own: 1\. Changes nothing\. same=True ##') -and ($cb -notmatch 'ERROR')) $cb
        Check '1.22.0: it names a Read me tab that does not say what the workbook is' ($cb -match 'Read me \| Problem \| The Read me tab has no line "This workbook is" that says Global Standards, Effort Standards or Program Standards\. The file''s name does not say either\.') ''
        Check '1.22.0: it names a row with no Name, a Name used twice and a Status it does not know, each with its row' (($cb -match 'Styles \| Problem \| 1 row\(s\) have values and no Name: row 5\.') -and ($cb -match 'Styles \| Problem \| 1 Name\(s\) are there more than once: body text \(rows 2 and 4\)\.') -and ($cb -match 'Styles \| Problem \| Styles, row 3 \(Heading A\), Status: "Maybe" was typed\. It accepts Approved, Draft or Retired\.')) ''
        Check '1.22.0: it names a missing key column, merged cells and column names that do not start on row 1' (($cb -match 'Phrases \| Problem \| There is no column named Phrase in row 1') -and ($cb -match 'Table looks \| Problem \| Some cells are merged') -and ($cb -match 'Captions \| Problem \| Row 1 is empty: the column names start on row 2\.')) ''
        Check '1.22.0: an older tab, a tab of your own and an empty tab are notes, and the older Setting column is accepted' (($cb -match 'Allowed styles \| Note \| A tab of the macros'' own older workbook[^|]*\| In the one layout this list lives in the Styles tab') -and ($cb -match 'My notes \| Note \| A tab of your own\. The tools keep it and never read it\.') -and ($cb -match 'Fonts allowed \| Note \| The tab is empty') -and ($cb -match 'Settings \| Fine \| 1 row\(s\), each with its Setting\.')) ''
        Check '1.22.0: the app''s workbook of today has no problems, and is named as an older workbook with an About tab' (($cb -match '## app: Global Standards \(quick\)\.xlsx \(Global Standards\): 0 problem\(s\), 1 note\(s\)\. The tools can read every tab they know\.') -and ($cb -match 'Read me \| Note \| An older workbook from the Stationkeeper app: it has an About tab and no Read me tab\. It is still read\. Going by the file''s name it is Global Standards\.') -and ($cb -match 'Table looks \| Fine \| \d+ row\(s\), each with its Name and a Status the tools know\.')) ''
        Check '1.22.0: a workbook that says what it is has nothing to report, and a missing file is refused' (($cb -match '## says: Kestrel Effort Standards\.xlsx \(Effort Standards\): 0 problem\(s\), 0 note\(s\)\.') -and ($cb -match '## missing: The workbook was not found\. Nothing was checked\.')) ''
        # 12o. 1.23.0: an effort's workbook found by the folder of the document in front.
        [string]$find = Join-Path $work 'Find'
        Remove-Item $find -Recurse -Force -ErrorAction SilentlyContinue
        foreach ($sub in 'Kestrel\Volume 1\Drafts', 'Osprey', 'Two', 'Older', 'None', 'Deep\a\b\c\d') { New-Item -ItemType Directory -Force (Join-Path $find $sub) | Out-Null }
        $fx = Join-Path $Root 'test\fixtures'
        Copy-Item (Join-Path $fx 'Kestrel Effort Standards.xlsx') (Join-Path $find 'Kestrel') -Force
        Copy-Item (Join-Path $fx 'Osprey standards.xlsx') (Join-Path $find 'Osprey') -Force
        Copy-Item (Join-Path $fx 'Kestrel Effort Standards.xlsx') (Join-Path $find 'Two') -Force
        Copy-Item (Join-Path $fx 'Osprey standards.xlsx') (Join-Path $find 'Two') -Force
        Copy-Item (Join-Path $fx 'Fictional Effort Formatting.xlsx') (Join-Path $find 'Older') -Force
        Copy-Item (Join-Path $fx 'Kestrel Effort Standards.xlsx') (Join-Path $find 'Deep') -Force
        $fe = RunW $word 'SKW_Test.TW_FindEffort' "$quickStd|$find"
        Write-Output "FINDEFFORT: $fe"
        Check '1.23.0: a document that is not saved gets no search, and the Global Standards stand alone' (($fe -match '^unsaved: use=\[\] line=\[\] lists=6 std=Standards: Global Standards \(quick\)\.xlsx ##') -and ($fe -notmatch 'ERROR')) $fe
        Check '1.23.0: an effort''s workbook two folders above the document is found, laid over, named in the report as found, and what it says is kept on the PC' ($fe -match '## two above: use=\[Kestrel Effort Standards\.xlsx\] line=\[effort\|Kestrel Effort Standards\.xlsx\] lists=7 std=Standards: Global Standards \(quick\)\.xlsx, with the effort''s Kestrel Effort Standards\.xlsx over it \(.*?; found by the document''s folder\) kept=True') ''
        Check '1.23.0: a program''s workbook beside the document is found whatever its file is called' ($fe -match '## program: use=\[Osprey standards\.xlsx\] line=\[program\|Osprey standards\.xlsx\] lists=7 std=Standards: Global Standards \(quick\)\.xlsx, with the program''s Osprey standards\.xlsx over it \(.*?; found by the document''s folder\) ## two:') ''
        Check '1.23.0: two such workbooks in one folder: none is used and the report says why' ($fe -match '## two: use=\[\] line=\[\] lists=6 std=Standards: Global Standards \(quick\)\.xlsx \(2 workbooks in [^)]*\\Find\\Two are an effort''s or a program''s standards, so none is used: keep one there, or point to one\)') ''
        Check '1.23.0: a workbook with the older name Effort Formatting and no Read me line is found by its name' ($fe -match '## older: use=\[Fictional Effort Formatting\.xlsx\] line=\[effort\|Fictional Effort Formatting\.xlsx\] lists=7 ') ''
        Check '1.23.0: nothing in the folder or above it, or a workbook more than three folders above: the Global Standards stand alone' (($fe -match '## none: use=\[\] line=\[\] lists=6 std=Standards: Global Standards \(quick\)\.xlsx ##') -and ($fe -match '## deep: use=\[\] line=\[\] lists=6 std=Standards: Global Standards \(quick\)\.xlsx ##')) ''
        Check '1.23.0: a workbook pointed to wins over the one in the folder, and clearing it says where the tools look' (($fe -match '## pointed: (use=\[Osprey standards\.xlsx\] line=\[\] lists=7 std=Standards: Global Standards \(quick\)\.xlsx, with the program''s Osprey standards\.xlsx over it .*?) ## cleared:') -and ($Matches[1] -notmatch 'found by') -and ($fe -match '## cleared: No effort''s workbook is pointed to now\. The tools look for one in the folder of the document in front')) ''
        # 12p. 1.24.0: the plain column names read beside the older ones; an effort's lists; a Draft phrase; Fonts allowed.
        [string]$names = Join-Path $work 'Names'
        Remove-Item $names -Recurse -Force -ErrorAction SilentlyContinue
        New-Item -ItemType Directory -Force $names | Out-Null
        foreach ($f in 'Heron Standards (old names).xlsx', 'Heron Standards (new names).xlsx', 'Heron Effort Standards.xlsx') { Copy-Item (Join-Path $Root "test\fixtures\$f") (Join-Path $names $f) -Force }
        $nn = RunW $word 'SKW_Test.TW_NewNames' $names
        Write-Output "NEWNAMES: $nn"
        Check '1.24.0: a workbook under the new, plain column names gives the table types, looks, heading and list numbering the same values as one under the older names' (($nn -match ' same=True len=\d{3,} ') -and ($nn -notmatch 'ERROR')) $nn
        Check '1.24.0: the values are really read: a look''s row style, its shading from a Settings name, an edge, and a type''s margins' (($nn -match 'old=\[\{std w=100 al=center m=2;2;7\.2;7\.2 caption:ZZ Table Caption,left,center,,yes,,Arial,10,') -and ($nn -match ' header:ZZ Table Head,left,center,1F3864,yes,,Arial,9,FFFFFF,2,2,,,yes,1\|1F3864,1\|1F3864,0\.5\|8EA9DB,')) $nn
        Check '1.24.0: a type that names its header look uses that row of Table looks, as the older Override cell did; kinds it does not have are absent' ($nn -match '\{key w=90 al=left m=3;3;6;6 caption:absent header:ZZ Table Head,left,center,D9E2F3,yes,,Arial,9,000000,2,2,,,yes,1\|1F3864,none,[^}]* total:absent notes:absent\}') $nn
        Check '1.24.0: a Draft look is not used, and Rows may break across pages is read from a table type' (($nn -match '\{std [^}]* divider:absent ') -and ($nn -match ' breaks=\[std=No;key=;\] ')) $nn
        Check '1.24.0: an edge cell is read in the app''s form and in the plain form a person could type' ($nn -match '## edges: 0\.5\|8EA9DB 0\.5\|8EA9DB none none \[\]') $nn
        Check '1.24.0: Capture''s writer fills the column a workbook names the new way' ($nn -match '## write: \[\] added=0 changed=1 now=upperRoman,0\.1,0\.6') $nn
        Check '1.24.0: a Draft phrase is not flagged' ($nn -match '^phrases=\[leverage;world-class\] ') $nn
        Check '1.24.0: an effort''s Phrases, Placeholders, Ignore, Page limits and Fonts allowed rows are laid over the Global Standards; a phrase it retires is dropped' (($nn -match '## effort: phrases=\[world-class;best of breed\] placeholders=1:\[Heron to supply\] ignore=1 limits=\[Volume I=25;\] fonts=2 std=') -and ($nn -match '7 row\(s\) added by the effort; 1 row\(s\) set for one volume were not used')) $nn
        Check '1.24.0: Check This Workbook tells Fonts allowed rows apart by Name and Used for, and names a true repeat' (($nn -match '## check new: Heron Standards \(new names\)\.xlsx \(Global Standards\): 1 problem\(s\)') -and ($nn -match 'Fonts allowed \| Problem \| 1 Name\(s\) are there more than once with the same Used for: Arial \(rows 2 and 4\)\.[^|]*\| On this tab a row is told apart by its Name and its Used for together')) $nn
        Check '1.24.0: one font for two uses, and a setting set again for one volume, are not problems' ($nn -match '## check effort: Heron Effort Standards\.xlsx \(Effort Standards\): 0 problem\(s\)') $nn
        # 12q. 1.25.0: New Workbook and Add a Read Me Tab.
        [string]$nb = Join-Path $work 'New book'
        Remove-Item $nb -Recurse -Force -ErrorAction SilentlyContinue
        New-Item -ItemType Directory -Force $nb | Out-Null
        foreach ($f in 'Global Standards (quick).xlsx', 'Fictional Effort Formatting.xlsx', 'Company Standards (app format 2).xlsx') { Copy-Item (Join-Path $Root "test\fixtures\$f") (Join-Path $nb $f) -Force }
        $nw = RunW $word 'SKW_Test.TW_NewBook' $nb
        Write-Output "NEWBOOK: $nw"
        Check '1.25.0: New Workbook makes a Global Standards workbook, says what it made and warns about an older app' (($nw -match '^g: Made Global Standards\.xlsx: a Global Standards workbook for Heron, with a Read me tab and 19 tabs, each with all its columns and no rows\.') -and ($nw -match 'Stationkeeper 4\.57\.0 or later reads them; an older Stationkeeper misreads them') -and ($nw -notmatch 'ERROR')) $nw
        Check '1.25.0: it never writes over a file, and refuses a missing name, an unknown kind and a missing folder' (($nw -match '## again: A file named Global Standards\.xlsx is already in that folder\. Nothing was made and nothing was changed') -and ($nw -match '## noname: A program''s workbook needs the program''s name\. Nothing was made\.') -and ($nw -match '## nokind: Say which kind') -and ($nw -match '## nofolder: The folder was not found\. Nothing was made\. x=0')) $nw
        Check '1.25.0: every tab of the new Global Standards has exactly the layout''s columns, in order, and no rows; Read me is first with the two lines in their cells' ($nw -match '## shape g: first=Read me tabs=21 readme=\[This workbook is\|Global Standards\|It belongs to\|Heron\|Stationkeeper and the Stationkeeper Macros both read and write this workbook\. You can edit it in Excel\.\] .* \{Styles:63\} .* \{Stationkeeper Admins:2\} allowed=21 match=19 of 19 bad=\[\]') $nw
        Check '1.25.0: an effort''s workbook has Page limits, no admins tab, and Volume after Name on the standards tabs' (($nw -match '## e: Made Kite Effort Standards\.xlsx: an Effort Standards workbook for Kite, with a Read me tab and 19 tabs') -and ($nw -match '## shape e: first=Read me tabs=21 readme=\[This workbook is\|Effort Standards\|It belongs to\|Kite\|[^\]]*\] .* \{Styles:64\} .* \{Page limits:4\} .* match=19 of 19 bad=\[\]') -and ($nw -notmatch '## shape e:[^#]*Stationkeeper Admins') -and ($nw -match '## styles e: cols=64 starts=ID\|Name\|Volume\|Category ')) $nw
        Check '1.25.0: the ID is out of sight, the less used columns are folded, and choices carry a drop-down' (($nw -match '## styles e: [^#]* idHidden=True Status=\[Approved,Draft,Retired\]open [^#]*Line rule=\[Multiple,Exactly,At least\]folded hidden=[1-9]\d') -and ($nw -match '## types g: [^#]* idHidden=True Alignment=\[Left,Centered,Right\]open [^#]*Has header row=\[TRUE,FALSE\]open hidden=[1-9]')) $nw
        Check '1.25.0: the tools read the new workbook: its kind, its tabs, and an effort''s laid over it' ($nw -match '## read: kind=Global Standards tabs=\d+ looks=0 eff=Effort Standards/Kite std=Standards: Global Standards\.xlsx, with the effort''s Kite Effort Standards\.xlsx over it') $nw
        Check '1.25.0: Capture''s writer adds a row to the new workbook under the plain names' ($nw -match '## write: \[\] added=1 row=Heading 1,Heading 1,decimal,%1,0\.5,id=\[\] hand=%1\.%2/%1') $nw
        Check '1.25.0: Check This Workbook finds no problem in a new workbook of either kind' (($nw -match '## check g: Global Standards\.xlsx \(Global Standards\): 0 problem\(s\)') -and ($nw -match '## check e: Kite Effort Standards\.xlsx \(Effort Standards\): 0 problem\(s\)')) $nw
        Check '1.25.0: Add a Read Me Tab adds the tab first, the kind is then read, and no other tab or row changes' (($nw -match '## add g: Global Standards \(quick\)\.xlsx now says what it is: Global Standards, belonging to Heron\. A Read me tab was added as its first tab\. No other tab was changed\.') -and ($nw -match '## after: kind=Global Standards looks (\d+)=\1 first=Read me tabs=14 readme=\[This workbook is\|Global Standards\|It belongs to\|Heron\|') -and ($nw -match '## check q: Global Standards \(quick\)\.xlsx \(Global Standards\): \d+ problem\(s\)[^#]*## [^#]*Read me \| Fine \| It says: This workbook is Global Standards\. It belongs to Heron\.')) $nw
        Check '1.25.0: a workbook that already says what it is is left alone; the kind comes from the file''s name or must be said' (($nw -match '## add again: Global Standards \(quick\)\.xlsx already says what it is: Global Standards, belonging to Heron\. Nothing was changed\.') -and ($nw -match '## add nokind: Say which kind Company Standards \(app format 2\)\.xlsx is') -and ($nw -match '## add e: Fictional Effort Formatting\.xlsx now says what it is: Effort Standards, belonging to Fictional\.') -and ($nw -match '## add named: Company Standards \(app format 2\)\.xlsx now says what it is: Program Standards, belonging to Osprey\.[^#]*first=Read me tabs=14 ')) $nw
        # 12r. 1.26.0: choices in Word's words are read, written and compared by meaning.
        $ch = RunW $word 'SKW_Test.TW_Choices'
        Write-Output "CHOICES: $ch"
        Check '1.26.0: an older word and Word''s word for the same choice are the same, for Alignment, Line rule and Number format' (($ch -match 'al:both\|Justified=True al:center\|Centered=True al:left\|Left=True al:right\|Right=True al:both\|Left=False ') -and ($ch -match 'lr:exact\|Exactly=True lr:atLeast\|At least=True lr:\|Multiple=True lr:exact\|At least=False ') -and ($ch -match 'fm:decimal\|1, 2, 3=True fm:upperRoman\|I, II, III=True fm:lowerRoman\|i, ii, iii=True fm:upperLetter\|A, B, C=True fm:lowerLetter\|a, b, c=True fm:bullet\|Bullet=True ')) $ch
        Check '1.26.0: letter case tells I, II, III from i, ii, iii; a word not known, or written otherwise than the app writes it, is never the same; List numbering knows Left indent (in) and Hanging (in)' (($ch -match 'fm:upperRoman\|i, ii, iii=False fm:I, II, III\|i, ii, iii=False fm:decimal\|1,2,3=False fm:odd\|odd=False ') -and ($ch -match 'left indent \(in\)=left indent \(pt\)\|hanging \(in\)=hanging \(pt\)')) $ch
        Check '1.26.0: in Other Word settings a choice stays in the app''s older word, and Multiple is left out' ($ch -match 'old:both,atLeast,\[\],upperRoman,Arial ') $ch
        # 12s. 1.27.0: a table type's own look is laid over the kind's own look, as the app does (B24).
        $tl = Join-Path $work 'type look'
        Remove-Item $tl -Recurse -Force -ErrorAction SilentlyContinue
        New-Item -ItemType Directory -Force $tl | Out-Null
        foreach ($f in 'Heron Standards (new names).xlsx', 'Heron Effort Standards (type look).xlsx') { Copy-Item (Join-Path $Root "test\fixtures\$f") (Join-Path $tl $f) -Force }
        $ty = RunW $word 'SKW_Test.TW_TypeLook' $tl
        Write-Output "TYPELOOK: $ty"
        Check '1.27.0: an effort''s type look that holds only its change is laid over the Global header look: its fill and the line it takes away change, every other value stays' (($ty -match '## effort=\[[^#]*\{heron [^}]*caption:absent header:ZZ Table Head,left,center,C00000,yes,,Arial,9,FFFFFF,2,2,,,yes,1\|1F3864,none,0\.5\|8EA9DB,0\.5\|8EA9DB,0\.5\|8EA9DB, [^}]*total:absent notes:absent\}') -and ($ty -notmatch 'ERROR')) $ty
        Check '1.27.0: the Global types are read as before, and the key type takes its whole named look' ($ty -match 'global=\[[^#]*\{key [^}]*header:ZZ Table Head,left,center,D9E2F3,yes,,Arial,9,000000,2,2,,,yes,1\|1F3864,none,') $ty
        Check '1.29.0 (G15): an effort''s change to the key type''s header (only a fill) is laid over the Global type''s own header look, which is over the kind''s: the effort''s fill, the Global type''s text color and the line it takes away' ($ty -match '## effort=\[[^#]*\{key [^}]*header:ZZ Table Head,left,center,112233,yes,,Arial,9,000000,2,2,,,yes,1\|1F3864,none,') $ty
        # 12t. 1.30.0: the forms agreed 2026-12-03 (tab stops, borders, the choice words) are read with the older forms; nothing new is written.
        $fo = RunW $word 'SKW_Test.TW_Forms'
        Write-Output "FORMS: $fo"
        Check '1.30.0: a Tab stops cell is read in the agreed form (inches, kind, leader; Clear), in any letter case, and in the older forms (inches alone, the app''s lower-case words, its bracket form in points)' (($fo -match '^tabs:\[36,0,0;234,1,0;468,2,1\] \[36,clear;72,3,2;144,4,3\] \[468,2,1\] old:\[36,0,0;90,0,0\] \[72,0,0\] \[468,2,1;36,0,0\] \[468,2,1;36,0,0;72,clear\] blank:\[\] ##') -and ($fo -notmatch 'ERROR')) $fo
        Check '1.30.0: a tab stop part that is not understood is named with why, never guessed at, and the parts understood are kept' ($fo -match 'badtabs:\[\]bad\{"6\.5 Rigth": "Rigth" is not a kind \(Left, Center, Right, Decimal, Bar\) or a leader \(Dots, Dashes, Line\)\} \[\]bad\{"30 Left": 30 inches is past the widest page Word allows \(22 inches\)\} \[72,0,0\]bad\{"x": "x" is not a position in inches\} \[\]bad\{"Clear 0\.5 Right": a cleared stop is only Clear and its position\} ##') $fo
        Check '1.30.0: a border cell is read in the agreed form (width, color, line, distance; the last two may be left off) and in the older forms (1 1F3864, the bracket form, none)' ($fo -match 'borders:\[0\.5\|1F3864\|Single\|\] \[0\.5\|1F3864\|Double\|4\] \[0\.5\|Automatic\|Dash dot dot\|\] old:\[1\|1F3864\|Single\|\] \[0\.5\|8EA9DB\|Single\|\] \[none\] \[none\] blank:\[\] ##') $fo
        Check '1.30.0: a border that is not understood is named with why: a width Word does not have, a color, a line, one part, a distance' ($fo -match 'badborders:\[\]bad\{"0\.6" is not one of Word''s line widths[^}]*\} \[\]bad\{"blue" is not a color \(six hex digits, or Automatic\)\} \[\]bad\{"Wavy" is not a line[^}]*\} \[\]bad\{it needs a width and a color, as 0\.5, 1F3864\} \[\]bad\{"40" is not a distance from the text in points \(0 to 31\)\} ##') $fo
        Check '1.30.0: the choice words are read in any letter case and in their older forms, by their tab; a word not known is ?, a bare outline number is not guessed, and other columns are left as they are' ($fo -match 'Type=Paragraph; Type=List; Type=List; Type=\?; Outline level=Level 3; Outline level=Body Text; Outline level=\?; Superscript or subscript=Subscript; Theme font=Body; Theme font=Headings; Vertical alignment=Center; Valign=Top; Orientation=Landscape; Caption position=Below; Separator=Hyphen; Separator=Em dash; Separator=Colon; Level=Avoid; Level=\?; Font=Arial; Level=2; Type=; ##') $fo
        Check '1.30.0: two cells are the same when they mean the same, by tab; what goes into Other Word settings is unchanged (nothing new is written)' ($fo -match '## same:True,False,True,False,True old:Paragraph,Level 3,both ##') $fo
        Check '1.30.0: a separator word gives its mark, and a mark written as itself (a non-breaking hyphen) or any other value stays as written' ($fo -match '## sep:-,\.,:,8212,8211,8209,\[\],slash ##') $fo
        Check '1.30.0: tab stops in the agreed form are put on a paragraph with their kinds and leaders; inches alone as before; a blank cell leaves them as they are' ($fo -match ' put:3=3 36/0/0 234/1/0 468/2/1 old:1=1 72/0/0 blank:0=1$') $fo
        [string]$forms = Join-Path $work 'Forms'
        Remove-Item $forms -Recurse -Force -ErrorAction SilentlyContinue
        New-Item -ItemType Directory -Force $forms | Out-Null
        Copy-Item (Join-Path $Root 'test\fixtures\Forms 1.30.0.xlsx') (Join-Path $forms 'Forms 1.30.0.xlsx') -Force
        $fb = RunW $word 'SKW_Test.TW_FormsBook' $forms
        Write-Output "FORMSBOOK: $fb"
        Check '1.30.0: Banned Phrases Review reads Level in any letter case as Banned or Avoid, and keeps a word it does not know as written' (($fb -match '^levels=\[leverage:Avoid;world-class:Banned;synergy:Sometimes;\] ') -and ($fb -notmatch 'ERROR')) $fb
        Check '1.30.0: a caption separator written as Em dash gives the em dash to page numbers by chapter' ($fb -match '\] chapter=1\|8212 ##') $fb
        Check '1.30.0: Check This Workbook names each cell it cannot read in the agreed forms, and only reads the workbook' ($fb -match '## check: Forms 1\.30\.0\.xlsx \(Global Standards\): 15 problem\(s\), 0 note\(s\)\. Each problem names its tab, its rows and what to do\. Tabs of your own: 0\. Changes nothing\. same=True ##') $fb
        Check '1.30.0: each one is named with its tab, column, row, value and why, and says how to write it' (($fb -match 'Styles \| Problem \| Styles, row 4 \(Odd style\), Tab stops: "6\.5 Rigth" was typed\. It accepts stops such as [^|]*\| Write each stop as its position[^|]* What is wrong: "6\.5 Rigth": "Rigth" is not a kind') -and ($fb -match 'Styles, row 4 \(Odd style\), Border right: "0\.5" was typed\. It accepts a line such as [^|]*\| Write the width in points, the color[^|]* What is wrong: it needs a width and a color, as 0\.5, 1F3864\.') -and ($fb -match 'Styles \| Problem \| 1 cell\(s\) in Border above cannot be read: row 4 says 0\.6, 1F3864 ') -and ($fb -match 'Styles, row 4 \(Odd style\), Outline level: "3" was typed\. It accepts Body Text, Level 1, [^|]*Level 8 or Level 9\. \| Pick one of them\. Letter case does not matter\. Or leave the cell blank\.') -and ($fb -match 'Table looks \| Problem \| 1 cell\(s\) in Tab stops cannot be read: row 3 says 30 ') -and ($fb -match 'Page setups, row 4 \(Odd page\), Orientation: "Sideways" was typed\. It accepts Portrait or Landscape\.') -and ($fb -match 'Captions, row 3 \(Figure body\), Separator: "slash" was typed\.') -and ($fb -match 'Phrases, row 4 \(synergy\), Level: "Sometimes" was typed\. It accepts Banned or Avoid\.')) $fb
        Check '1.30.0: the agreed forms and the older ones in the same workbook are not problems' (($fb -notmatch 'Table types \| Problem') -and ($fb -notmatch 'Page numbering \| Problem') -and ($fb -notmatch 'row 2 says') -and ($fb -notmatch 'row 3 says (paragraph|level 1|Superscript|\+Headings|\[\[468|None)')) $fb
        # 12u. 1.31.0: Capture Styles writes the forms agreed 2026-12-03, as Stationkeeper 4.109.0 writes them; New Workbook gains their drop-downs.
        # Word's Priority 7 is kept as 6 in the style's XML (w:uiPriority), which both tools read: the order expected is 6.
        [string]$cf = Join-Path $work 'Capture forms'
        Remove-Item $cf -Recurse -Force -ErrorAction SilentlyContinue
        New-Item -ItemType Directory -Force $cf | Out-Null
        Copy-Item (Join-Path $Root 'test\fixtures\Global Standards (capture).xlsx') (Join-Path $cf 'Global Standards (capture).xlsx') -Force
        $cfo = RunW $word 'SKW_Test.TW_CaptureForms' ($cf + '|' + (Join-Path $cf 'Global Standards (capture).xlsx'))
        Write-Output "CAPTUREFORMS: $cfo"
        Check '1.31.0: New Workbook gives the agreed choice columns their drop-downs, by tab, and none to a column of the same name elsewhere' (($cfo -cmatch 'Type=\[Paragraph,Character,Table,List\]\w+ Outline level=\[Body Text,Level 1,Level 2,Level 3,Level 4,Level 5,Level 6,Level 7,Level 8,Level 9\]') -and ($cfo -cmatch 'Superscript or subscript=\[Superscript,Subscript\]') -and ($cfo -cmatch 'Theme font=\[Body,Headings\]') -and ($cfo -match '## seed: \[\] added=1') -and ($cfo -cmatch 'Vertical alignment=\[Top,Center,Bottom\]\w+ ') -and ($cfo -cmatch 'Caption position=\[Above,Below\]') -and ($cfo -cmatch 'Label=\[\]\w+ Separator=\[Hyphen,Period,Colon,Em dash,En dash\]') -and ($cfo -cmatch 'Starts at=\[\]\w+ Separator=\[Hyphen,Period,Colon,Em dash,En dash\]') -and ($cfo -cmatch 'Phrase=\[\]\w+ Level=\[Banned,Avoid\]') -and ($cfo -cmatch 'List=\[\]\w+ Level=\[=IF\(ISFORMULA\(') -and ($cfo -cmatch 'Orientation=\[Portrait,Landscape\]') -and ($cfo -notmatch 'ERROR')) $cfo
        Check '1.31.0, 1.52.0: the check names Type in Word''s words, and the write captures the three styles for the effort' (($cfo -cmatch '## check: 3 style\(s\) of this document are not on[^#]*## [^#]*\| ZZ Tabs \| Paragraph \| Not there \| Captured for the effort: Type: Paragraph;') -and ($cfo -cmatch '\| ZZ Sup \| Character \| Not there') -and ($cfo -match '## write: 3 style\(s\) captured for the effort\. The Stationkeeper app puts it on the effort''s list')) $cfo
        Check '1.31.0: Tab stops, the borders and Shading are written in the agreed forms (inches, kind, leader; width, color, line, distance)' ($cfo -cmatch '## ZZ Tabs: Type=Paragraph; Tab stops=0\.5; 3\.25 Center; 6\.5 Right Dots; Border above=1, 1F3864; Border below=0\.5, 1F3864, Double, 4; Shading \(hex, or none\)=D9E2F3;') $cfo
        Check '1.31.0: the values a style sets itself are written: strikethrough, spacing, kerning, spelling, outline level in words, hyphenation, spacing between, gallery, order' ($cfo -match '## ZZ Tabs:[^#]* Strikethrough=True; Character spacing \(pt\)=1; Kerning from \(pt\)=14; Do not check spelling=True;[^#]* Outline level=Level 2; No hyphenation=True; No space between paragraphs of the same style=True; Show in the Styles gallery=True; Order in the gallery=6;') $cfo
        Check '1.31.0: Theme font and Linked style are left blank, as the app leaves them for a style it learns' (($cfo -notmatch '## ZZ \w+:[^#]*Theme font=') -and ($cfo -notmatch '## ZZ \w+:[^#]*Linked style=')) $cfo
        Check '1.31.0: a leader the agreed words do not name keeps the bracket form in points; a character style has no paragraph values' (($cfo -cmatch '## ZZ Heavy: Type=Paragraph; Tab stops=\[\[72\.0, "right", "heavy"\]\];') -and ($cfo -cmatch '## ZZ Sup: Type=Character;[^#]* Character spacing \(pt\)=0\.5; Superscript or subscript=Superscript;') -and ($cfo -notmatch '## ZZ Sup:[^#]*(Tab stops|Border|Outline level|No hyphenation)')) $cfo
        Check '1.31.0: the macros'' own readers read each written cell as the stops and lines set in Word; Paragraph is the same as paragraph' ($cfo -match '## read: tabs=\[36,0,0;234,1,0;468,2,1\] above=\[1\|1F3864\|Single\|\] below=\[0\.5\|1F3864\|Double\|4\] heavy=\[[^\]]*\] same=True held=paragraph,numbering,Level 2,Above') $cfo
        Check '1.31.0: the document''s style XML and the cells are kept for the same-result check with Stationkeeper' ((Test-Path (Join-Path $cf 'forms-styles.xml')) -and ((Get-Content (Join-Path $cf 'forms-cells.txt') -Raw) -match 'ZZ Tabs\|Tab stops\|0\.5; 3\.25 Center; 6\.5 Right Dots')) ''
        # 12v. 1.32.0: the Styles tab is read by Name and Set together (open item B25; his answer to U2, 2026-12-03).
        [string]$nsf = Join-Path $work 'Name and Set'
        Remove-Item $nsf -Recurse -Force -ErrorAction SilentlyContinue
        New-Item -ItemType Directory -Force $nsf | Out-Null
        $fb = RunW $word 'SKW_Test.TW_FindBox' (Join-Path $work 'Find box')
        Check '1.65.0: the box that says the folder is being looked through closes after the look' ($fb -match '## found=True ## box said=\[[^\]]*Looking for the effort[^\]]*\] now=\(no window\)$') $fb
        $ns = RunW $word 'SKW_Test.TW_NameSet' $nsf
        Write-Output "NAMESET: $ns"
        Check '1.32.0: the workbook writer keeps two rows of one name when their Sets differ, and adds nothing the second time' (($ns -match '## write: \[\] added=3 same=0 ## again: \[\] added=0 same=3 ## template: \[\] added=1') -and ($ns -notmatch 'ERROR')) $ns
        Check '1.32.0: a name''s blank-Set row is the standard''s, a set''s own row is that set''s, else the blank-Set row; a name only another set holds is not this set''s' ($ns -match '## rows=3 std=Arial pl=Aptos rfp=Arial case=Aptos only=Calibri onlypl=\(none\) onlyrfp=Calibri') $ns
        Check '1.32.0: the style set in use is the Style set the Templates tab names for the document''s template; none when the template has no row' ($ns -match '## inuse=\[Page-limited RFP\] other=\[\] said=\[[^\]]*\] own=\[\] none=\[\]') $ns
        Check '1.65.0: a document on another template is said to be; one on a template of the list is not' ($ns -match 'said=\[This document is on another template, ZZ Other\. Check that these values belong in it\. \] own=\[\]') $ns
        Check '1.65.0: the box that says the standards workbook is being read closes when it is read, when no tool had one open' ($ns -match '## box said=\[[^\]]*Reading the standards workbook[^\]]*\] now=\(no window\)') $ns
        Check '1.32.0: an effort''s row is laid over the row of its own Name and Set only' ($ns -match '## overlay: body rows=2 std=Arial pl=Georgia') $ns
        Check '1.32.0: Check This Workbook does not call a repeated Name a problem when its Set differs' (($ns -match '## fine: [^#]*## [^#]*Styles \| Fine \| 3 row\(s\), each with its Name and a Status the tools know\.') -and ($ns -notmatch '## fine: [^#]*## [^#]*Styles \| Problem')) $ns
        Check '1.32.0: it names a Name repeated with the same Set, and says a row is told apart by its Name and its Set' ($ns -match '## repeat: [^#]*## [^#]*Styles \| Problem \| 1 Name\(s\) are there more than once with the same Set: ZZ Body \(rows 3 and 5\)\. \| On this tab a row is told apart by its Name and its Set together\.') $ns
        Check '1.32.0: Capture checks against the set in use: the set''s own row or the blank-Set row, and names the set and its template' (($ns -match '## setcheck: 2 style\(s\) of this document are not on the effort''s styles for the style set Page-limited RFP \(the template ZZ Heron Proposal names it on the Templates tab\); 1 already are\.') -and ($ns -match '\| ZZ Body \| Paragraph \| Already there for Page-limited RFP \(Approved\) \| Left as it is') -and ($ns -match '\| ZZ Only \| Paragraph \| Not there \| Captured for the effort, set Page-limited RFP: ')) $ns
        Check '1.32.0, 1.52.0: Capture keeps the styles for the effort with the set in use; the Global rows stay as they were; the second time it adds nothing' (($ns -match '## setwrite: 2 style\(s\) captured for the effort for the style set Page-limited RFP') -and ($ns -match '## after: only=\[RFP:Draft\] new=\[\] body=\[:Approved;Page-limited RFP:Approved;Page-limited RFP:Approved\] captured=\[ZZ Only:Page-limited RFP;ZZ New:Page-limited RFP\]') -and ($ns -match '## setagain: Every one of those styles is already on the effort''s styles or captured for the style set Page-limited RFP[^#]*Nothing was written\.')) $ns
        Check '1.32.0, 1.52.0: with no set in use any row of the name is there, a style captured for a set is not, and a new capture has a blank Set' (($ns -match '## noset: 2 style\(s\) of this document are not on the effort''s styles; 2 already are\.') -and ($ns -match '\| ZZ Only \| Paragraph \| Already there \(Draft\) \| Left as it is') -and ($ns -match '## nosetwrite: 2 style\(s\) captured for the effort\. [^#]* plain=\[\] captured=\[ZZ Only:Page-limited RFP;ZZ New:Page-limited RFP;ZZ New:;ZZ Plain:\]$')) $ns
        # 12w. 1.33.0 (M-FU): Apply First-Use Fixes applies the Stationkeeper app's first_use_fixes.json (fictional Kestrel text).
        [string]$fuf = Join-Path $work 'First use'
        Remove-Item $fuf -Recurse -Force -ErrorAction SilentlyContinue
        New-Item -ItemType Directory -Force $fuf | Out-Null
        $fu = RunW $word 'SKW_Test.TW_FirstUse' $fuf
        Write-Output "FIRSTUSE: $fu"
        Check '1.33.0: with no answers from the app it says so, points to First use on Our drafts, and changes nothing' (($fu -match '^none: NO\| offers=True same=True revs=0') -and ($fu -notmatch 'ERROR')) $fu
        Check '1.33.0: the answers file is found in the Stationkeeper Data folder of the effort folder the document is in' ($fu -match '## file=\[Stationkeeper Data\\first_use_fixes\.json\]') $fu
        Check '1.33.0: it applies the fixes as tracked changes and skips text that changed since the check, and a fix whose first use is gone' (($fu -match '## all: Applied 5 change\(s\) as tracked changes from the Stationkeeper app''s first-use answers for Volume 1 \(checked 2026-12-07 12:00\)\. / 3 skipped: the text changed') -and ($fu -match '## tracked=True track=False')) $fu
        Check '1.33.0: the report lists what was skipped and why' (($fu -match '\| OLM \| Spelled out again \| Osprey Link Module \(OLM\) \| OLM \| Skipped: the text changed since the app''s check') -and ($fu -match '\| ZRT \| Used before it is spelled out \| ZRT \| Zone Relay Tower \(ZRT\) \| Skipped: the text changed') -and ($fu -match '\| ZRT \| Used before it is spelled out \| SPB \| ZRT \| Skipped: its first use was skipped')) $fu
        Check '1.33.0: run again, the changes already made count as done and nothing more changes' ($fu -match '## again: Applied 0 change\(s\) [^#]*/ 5 were already done\. / 3 skipped') $fu
        # 1.48.0 (M-XR, app 4.253.0 XR3): Apply Cross-reference Fixes from the app's Copy Review.
        # 1.58.0 (M-TS, app 4.332.0): the template set an effort starts from.
        [string]$tsf = Join-Path $work 'Template sets'
        Remove-Item $tsf -Recurse -Force -ErrorAction SilentlyContinue
        New-Item -ItemType Directory -Force $tsf | Out-Null
        $ts = RunW $word 'SKW_Test.TW_TemplateSet158' $tsf
        Write-Output "TEMPLATESET158: $ts"
        Check '1.58.0 (M-TS): with no effort the Global Standards stand alone' (($ts -match '^global: body_size=11,table_size=9,only_global=yes, captions=1 phrases=1 field=docnum ##') -and ($ts -notmatch 'ERROR at')) $ts
        Check '1.58.0 (M-TS): each tab the set''s workbook fills takes the Global tab''s place, the effort''s values go over it, and the lists, the fields and a tab with no rows stay Global' ($ts -match '## set: body_size=13,table_size=10, captions=1 phrases=1 field=docnum key=True ') $ts
        Check '1.58.0 (M-TS): the choice and every report name the set' (($ts -match '## choose: [^#]*from the template set Programs; 1 value\(s\) changed') -and ($ts -match ' std=Standards: Global Standards\.xlsx, with the effort''s Kestrel_Effort_Standards\.xlsx over it \(from the template set Programs; 1 value')) $ts
        Check '1.58.0 (M-TS): Global Standards or Efforts on the line is the first set, the Global workbook itself' (($ts -match '## first: body_size=13,table_size=9,only_global=yes, [^#]*note=\[1 value\(s\) changed') -and ($ts -match '## efforts: body_size=13,table_size=9,only_global=yes, ')) $ts
        Check '1.58.0 (M-TS): a set with no workbook there is said, and the Global Standards are used; once its workbook arrives it is read' (($ts -match '## gone: body_size=13,table_size=9,only_global=yes, [^#]*note=\[its template set Harbor Plans has no workbook beside the Global Standards') -and ($ts -match '## arrives: body_size=13,table_size=10, ')) $ts
        Check '1.58.0 (M-TS): the three Read me lines are read, beside the label or after a colon' ($ts -match '## lines: Program Standards/Osprey/Programs two: Program Standards/Osprey$') $ts
        # 1.57.0 (M-OP, app 4.315.0 BD-E): choices made on purpose, as comments in the open document.
        [string]$opf = Join-Path $work 'On purpose'
        Remove-Item $opf -Recurse -Force -ErrorAction SilentlyContinue
        New-Item -ItemType Directory -Force $opf | Out-Null
        $op = RunW $word 'SKW_Test.TW_OnPurpose157' $opf
        Write-Output "ONPURPOSE157: $op"
        Check '1.57.0 (M-OP): with nothing from the app it says so and adds nothing' (($op -match '^none: Nothing is marked on purpose [^#]* n=0 ##') -and ($op -notmatch 'ERROR at')) $op
        Check '1.57.0 (M-OP): a comment on each choice still here, by the name Stationkeeper, which the app''s Submission Check looks for; the one whose words are gone is counted; no text or tracking changes' (($op -match '## show: 2 choice\(s\) made on purpose in Volume II have a comment\. 1 could not be found here') -and ($op -match '## scopes=\[GCS\]\[Ground Control Station \(GCS\)\] ours=2 text=True revs=0 track=True')) $op
        Check '1.57.0 (M-OP): run again, none is there twice' ($op -match '## again: 2 choice\(s\)[^#]* n=4 ##') $op
        Check '1.57.0 (M-OP): taken out, a person''s comments stay, also one worded like the app''s; one Undo puts them back' (($op -match '## out: Took out 2 comment\(s\) by Stationkeeper\. 2 other comment\(s\) are still here\.[^#]* left=(?:\[Is this right\?\]\[On purpose: we say this twice\. Please keep it this way\.\]|\[On purpose: we say this twice\. Please keep it this way\.\]\[Is this right\?\]) text=True ## undone=4')) $op
        Check '1.57.0 (M-OP): one with a reply stays, and says so' ($op -match '## reply: Took out 1 comment\(s\) by Stationkeeper\.[^#]* 1 of them are by Stationkeeper with a reply') $op
        Check '1.57.0 (M-OP): two volumes and no match by name: the volumes to pick from' ($op -match '## vols: VOLS\|Volume I;Volume II ##') $op
        [string]$xrf = Join-Path $work 'Cross references'
        Remove-Item $xrf -Recurse -Force -ErrorAction SilentlyContinue
        New-Item -ItemType Directory -Force $xrf | Out-Null
        $xr = RunW $word 'SKW_Test.TW_XRef148' $xrf
        Write-Output "XREF148: $xr"
        Check '1.48.0 (M-XR): the test draft has its caption and its broken reference' (($xr -match '^built: p3=\[Figure 1\. Kestrel ground station\] p4=\[See Error! Reference source not found\. for the staffing\.\]') -and ($xr -notmatch 'ERROR at')) $xr
        Check '1.48.0 (M-XR): with no fixes from the app it says so and changes nothing' ($xr -match '## none: NO\|') $xr
        Check '1.48.0 (M-XR): the fixes file is found in the effort folder''s Stationkeeper Data folder' ($xr -match '## file=\[Stationkeeper Data\\xref_fixes\.json\]') $xr
        Check '1.48.0 (M-XR): the broken one points to the heading and the typed Figure 1 is linked; a section with no number and a gone sentence are skipped with why' (($xr -match '## apply: Applied 2 cross-reference fix\(es\) from the Stationkeeper app''s Copy Review; 2 skipped') -and ($xr -match 'Skipped: the heading has no number in Word') -and ($xr -match 'Skipped: its sentence is not in this document any more')) $xr
        Check '1.48.0 (M-XR): the document now holds the two cross-references, tracked, and tracking is put back' (($xr -match '## refs=\[Ground segment\]\[Figure 1\]') -and ($xr -match 'tracked=True track=False') -and ($xr -match '## p6=\[Teams follow Section 1\.1 now\.\]')) $xr
        Check '1.33.0: spelled out at first use, the acronym after it, and a spelled-out form taken away where the acronym is never used again' ($fu -match '## text=\[The Kestrel Range Instrument \(KRI\) records each pass over the range\. / Each KRI is checked before the survey\. / The KRI is calibrated again at the end\. / The field data log is kept for a year\. / The Survey Planning Board \(SPB\) meets weekly\. The SPB reviews the SPB notes\. / The Osprey Link Module notes are filed\.\]') $fu
        Check '1.33.0: one at a time: Apply, Skip, then Apply this and the rest' (($fu -match '## step: Applied 4 change\(s\) [^#]*/ 1 skipped by you\.') -and ($fu -match '## steptext=\[The Kestrel Range Instrument \(KRI\) records each pass over the range\. / Each Kestrel Range Instrument \(KRI\) is checked before the survey\. / The KRI is calibrated again')) $fu
        Check '1.33.0: one Ctrl+Z undoes it all' ($fu -match '## undo: same=True revs=0') $fu
        $fm = RunW $word 'SKW_Test.TW_FirstUseMany' $fuf
        Write-Output "FIRSTUSEMANY: $fm"
        Check '1.33.1 (WF2): words found in thousands of places do not hold Word: the first use is spelled out, the rest skipped and listed, within a minute' (($fm -match '^many: Applied 1 change\(s\)') -and ($fm -match '1 skipped') -and ($fm -match '## quick=True') -and ($fm -notmatch 'ERROR')) $fm
        Check '1.33.0: a file no volume names is not guessed at when the effort has several; a volume with no fixes says so' (($fu -match '## othername: NO\|The Stationkeeper app''s first-use answers name no volume') -and ($fu -match '## vol2: NO\| True')) $fu
        Check '1.33.0: a document outside any effort folder uses the linked effort''s answers' ($fu -match '## linked=\[True\]') $fu
        # 12w2. 1.36.0 (M-FU2, app 4.197.0 FU4): the First Use window and one set of answers with the app.
        $f6 = RunW $word 'SKW_Test.TW_FirstUse136' $fuf
        Write-Output "FIRSTUSE136: $f6"
        Check '1.36.0: the window opens on the volume of this draft, 1 of 3, the app''s answer shown' (($f6 -match '^open: \[\] vol=Volume 1 ## first: count=1 of 3 \| term=KRI   Kestrel Range Instrument \| kind=Used before it is spelled out \| change="KRI" becomes "Kestrel Range Instrument \(KRI\)" / "Kestrel Range Instrument \(KRI\)" becomes "KRI" \| Answer: Accept \(in the app\) \| status= \| back=False next=True vols=1') -and ($f6 -notmatch 'ERROR')) $f6
        Check '1.36.0: Next shows a finding not answered yet; Leave as it is keeps it for the app in first_use_word.json and changes no text (1.41.0: a Used once one is Keep the acronym)' (($f6 -match '## next: count=2 of 3 \| term=FDL   field data log \| kind=Used once [^#]*Answer: Not answered yet') -and ($f6 -match '## leave: count=3 of 3 \| term=SPB [^#]*Answer: Accept \(in Word\) \| status=Acronym kept\.') -and ($f6 -match '## wordleave=True textsame=True')) $f6
        Check '1.36.0: Fix makes the change now as tracked changes; Fix all answered Fix makes the one answered Fix in Word, later than the app''s Leave' (($f6 -match '## back: count=1 of 3 ') -and ($f6 -match '## fix: count=2 of 3 [^#]*status=Fixed: 2 tracked change\(s\)\. [^#]* revs=True') -and ($f6 -match '## all: [^#]*status=1 accepted finding\(s\) made as tracked changes\.')) $f6
        Check '1.36.0: the fixes are kept as Fixed in Word in the window''s own file; the app''s file is never written' (($f6 -match '## wordfixed=True,True') -and ($f6 -match '## appsame=True')) $f6
        Check '1.36.0: the text after accepting, and the answers read back' (($f6 -match '## text=\[The Kestrel Range Instrument \(KRI\) records each pass over the range\. / Each KRI is checked before the survey\. / The Kestrel Range Instrument \(KRI\) is calibrated again at the end\. / The field data log \(FDL\) is kept for a year\. / The Survey Planning Board \(SPB\) meets weekly\. The SPB reviews the SPB notes\. / The Osprey Link Module notes are filed\.\]') -and ($f6 -match '## reopened: Fixed in Word \(in Word\) / Keep the acronym \(in Word\) / Fixed in Word \(in Word\)')) $f6
        Check '1.36.0: the window wears the Stationkeeper look' ($f6 -match '## brand: [^#]*modeless') $f6
        # 12w3. 1.41.0 (M-UO, app 4.211.1 UO-B): a Used once finding is Write it out here or Keep the acronym (his answers UO1, UO2 of 2026-12-16).
        $uo = RunW $word 'SKW_Test.TW_UsedOnce141' $fuf
        Write-Output "USEDONCE141: $uo"
        Check '1.41.0: a Used once finding says Used once, and its buttons are Write it out here and Keep the acronym; other kinds are Accept and Deny (1.47.0); KRI, never spelled out, is Missing first use (1.47.0)' (($uo -match '^open: \[\] kinds=Used once/Missing first use buttons=Write it out here\|Keep the acronym/Accept\|Deny') -and ($uo -match '## first: count=1 of 4 [^#]* buttons=Write it out here/Keep the acronym') -and ($uo -notmatch 'ERROR')) $uo
        Check '1.41.0: Write it out here makes the app''s change as a tracked change; Keep the acronym on one standing alone spells it out there' (($uo -match '## write: count=2 of 4 [^#]*status=Written out: 1 tracked change\(s\)\.') -and ($uo -match '## keep: count=3 of 4 [^#]*status=Acronym kept, spelled out here\.')) $uo
        Check '1.41.0: one whose single use is in a picture says so and changes nothing; the answers are kept for the app in Used once words' (($uo -match '## shown: count=4 of 4 \| term=ZRT [^#]*change=Its one use is in a picture: write it out there, or keep the acronym\. [^#]*buttons=Write it out here/Keep the acronym') -and ($uo -match '## picture: count=4 of 4 [^#]*status=Its one use is in a picture: write it out there\. Nothing was changed\.') -and ($uo -match '## word=True,True,True') -and ($uo -match '## answers: Written out in Word \(in Word\) / Keep the acronym \(in Word\) / Not answered yet')) $uo
        Check '1.41.0: the text after accepting: FDL written out, OLM spelled out at its one use' ($uo -match '## text=\[The KRI records each pass over the range\. / [^\]]*The field data log is kept for a year\. / [^\]]*The Osprey Link Module \(OLM\) notes are filed\.\]') $uo
        # 12w5. 1.44.0 (M-FT, app 4.232.0 FT-A): below the first-use number and Spelled out differently (his answers FT1, FT3 of 2026-12-18).
        $ft = RunW $word 'SKW_Test.TW_FirstTight144' $fuf
        Write-Output "FIRSTTIGHT144: $ft"
        Check '1.44.0: below the number is Write it out here or Keep the acronym; Spelled out differently is Accept or Deny (1.47.0)' (($ft -match '^open: \[\] kinds=Below the first-use number/Spelled out differently buttons=Write it out here\|Keep the acronym/Accept\|Deny') -and ($ft -notmatch 'ERROR')) $ft
        Check '1.44.0: Keep the acronym below the number changes nothing; Fix on Spelled out differently puts the list''s words in' (($ft -match '## keep: [^#]*status=Acronym kept\. \|[^#]* revs=0') -and ($ft -match '## fix: [^#]*status=Fixed: 1 tracked change\(s\)\.') -and ($ft -match '## text=\[[^\]]*The Survey Planning Group \(SPB\) meets weekly\.')) $ft
        Check '1.44.0: Acronym Quick Check: 2 uses in the running text is below the number 3 (no first use); 3 uses needs it' (($ft -match '## quick: 2 acronym\(s\), 1 not spelled out at first use') -and ($ft -match '\| KZQV \| 2 \| [^#]*\| 2 \| No, below 3 \|') -and ($ft -match '\| KXRT \| 3 \| [^#]*\| 3 \| Yes \|') -and ($ft -match '1 used fewer than 3 times in the running text')) $ft
        # 12w4. 1.42.0 (M-HS, open item 190; his answers of 2026-12-18): Remove Shapes from Headers and Footers, and D36.
        $hs = RunW $word 'SKW_Test.TW_HeaderShapes142'
        Write-Output ("HFSHAPES142: " + ($hs -replace "`r", ' / '))
        Check '1.42.0 (D36): each header or footer counts its own floating shapes, not every header''s and footer''s' (($hs -match '^counts=5/0/1/1/\d inline=2 all=7 link3=True') -and ($hs -match '\| 2 \| \d+ \| Letter portrait \| own \| \(1 floating object\(s\)\) \|') -and ($hs -notmatch 'ERROR')) $hs
        Check '1.42.0: the scan finds five groups in the whole document; a linked header is visited once at its source; the field line is apart' ($hs -match '## scan: 9 shape\(s\) found in the headers and footers\. groups=pic\|Pictures \(3\): Section 1 header, Section 1 footer, Section 2 header \(first page\)\|3\|0 ; wm\|Watermarks \(1\): Section 1 header\|1\|0 ; tb\|Text boxes \(1\): Section 1 header\|1\|0 ; drawn\|Drawn shapes and lines \(3\): Section 1 header, Section 1 footer, Section 2 header\|3\|0 ; field\|Holds a page number or other field \(1\): Section 1 header\|1\|0') $hs
        Check '1.42.0: the window opens with nothing ticked and Remove off; Pictures opens to one row per shape (kind, where, name, size); a hidden header says so' (($hs -match '## first: scope=doc all=False groups=\[Pictures \(3\)[^\]]*= False\]') -and ($hs -match '## first: [^#]*open=Pictures: each one rows=\[Picture / Section 1 header / Kestrel logo / 0\.56 x 0\.56 in /  = False\]\[Picture / Section 1 footer / In line with text / [^\]]*= False\]\[Picture / Section 2 header \(first page\) \(not shown on any page\) / Hidden logo / [^\]]*= False\]') -and ($hs -match '## first: [^#]*remove=False')) $hs
        Check '1.42.0: a group''s tick ticks its rows; a row''s own tick leaves the group partly ticked' (($hs -match '## pictures: [^#]*\[Pictures \(3\)[^\]]*= True\][^#]*remove=True') -and ($hs -match '## row0: [^#]*\[Pictures \(3\)[^\]]*= some\][^#]*Kestrel logo / [^\]]*= False\]')) $hs
        Check '1.42.0: Show selects the shape in its footer and leaves the window open; one in a header no page shows says why' (($hs -match '## showhidden: [^#]*status=This one is in Section 2 header \(first page\), which no page shows \(Different first page is off for section 2\), so it cannot be shown on a page\.') -and ($hs -match '## show: [^#]*status=Shown: Picture in Section 1 footer\. sel=9')) $hs
        Check '1.42.0: All ticks every group but not the field line, and clears them all when pressed again' (($hs -match '## all: scope=doc all=True groups=[^#]*\[Holds a page number or other field \(1\)[^\]]*= False\]') -and ($hs -match '## allagain: scope=doc all=False [^#]*remove=False')) $hs
        Check '1.42.0: Remove takes the ticked ones from the open document in one step and says what it kept; one Undo puts them all back' (($hs -match '## remove: [^#]*status=Removed 4: Pictures 2, Watermarks 1, Text boxes 1\. Kept 1 that holds a page number or other field\. One Ctrl\+Z puts them all back\.') -and ($hs -match '## after=3/0/1/0/\d inline=1 all=4 ') -and ($hs -match '## undone=5/0/1/1/\d inline=2 all=7 ')) $hs
        Check '1.42.0: This section lists the cursor''s section, says its linked header will be unlinked first, and removes from it only' (($hs -match '## sec: 4 shape\(s\) found in the headers and footers of section 3\.') -and ($hs -match 'notes=Section 3''s header is linked to section 2''s: it will be unlinked first, so only section 3 changes\.') -and ($hs -match '## secform: scope=section ') -and ($hs -match '## secremove: Removed 1: Drawn shapes and lines 1\. Unlinked first from the section before: Section 3 header\. One Ctrl\+Z puts them all back\. ## secafter=5/0/1/1/0 inline=2 all=\d+ link3=False names=\[1:(?:[^,\]]+,){5}\] \[2:Band,\] \[3:\]')) $hs
        Check '1.42.0: a document with no shapes in its headers and footers says so; the window wears the Stationkeeper look' (($hs -match '## empty: 0 shape\(s\) found in the headers and footers\.') -and ($hs -match '## emptyform: [^#]*none=No pictures, watermarks, text boxes, drawn shapes or objects in the headers and footers\.') -and ($hs -match '## brand: [^#]*modeless')) $hs
        # 12x. 1.37.0 (M-XS, app 4.201.0 XS-B): Not a term here and Add to exclusion list on selected text.
        $xs = RunW $word 'SKW_Test.TW_Exclude137' $fuf
        Write-Output "EXCLUDE137: $xs"
        Check '1.37.0: the selected words as written; the tab by the app''s rule (an English word to Terminology)' (($xs -match '^nosel=\[\] tab=Acronyms, Abbreviations, Units/Terminology/Acronyms, Abbreviations, Units') -and ($xs -match '## sel=\[KRI\]') -and ($xs -notmatch 'ERROR')) $xs
        Check '1.37.0: Not a term here goes to not_here_word.json only, with its sentence and document' (($xs -match '## place: KRI: not a term in this place\.') -and ($xs -match '## effort: FDL: Not a term in this effort\. It is not on any exclusion list\.') -and ($xs -match '## json: two=True,True doc=True format=True')) $xs
        Check '1.37.0: This effort writes the row straight into the effort''s workbook, once; 1.52.0: its Note says Added from Macro and the document' (($xs -match '## book: KRI: on this effort''s Exclusion List \(Acronyms, Abbreviations, Units\), marked Added from Macro\.') -and ($xs -match '## again: KRI is already on this effort''s Exclusion List\.') -and ($xs -match '## bookrow=KRI\|Acronyms, Abbreviations, Units\|True\|Added from Macro, Kestrel Volume 1\.docx')) $xs
        Check '1.52.0 (MC1): no Every effort; an older ribbon''s every goes on this effort''s list, and the shared Exclusion Lists and Ordinary Words are never written' (($xs -match '## every: survey: on this effort''s Exclusion List \(Terminology\), marked Added from Macro\.') -and ($xs -match '## every2: KRI is already on this effort''s Exclusion List\.') -and ($xs -match '## row3=survey\|Terminology row4=\[\]') -and ($xs -match '## sharedrows= tabs=1') -and ($xs -match '## ordinary=\|')) $xs
        Check '1.37.0: a workbook held open is not written and says so; no effort workbook says so; 1.52.0: the shared list held open does not matter' (($xs -match '## sharedheld: ZQV: on this effort''s Exclusion List') -and ($xs -match '## held: The effort''s workbook is open in Excel, so nothing was written to it\.') -and ($xs -match '## nobook: This document''s effort has no workbook yet')) $xs
        $lp = RunW $word 'SKW_Test.TW_LocalPath' $work
        Write-Output "LOCALPATH: $lp"
        Check '1.11.0: a workbook named by its OneDrive or SharePoint web address is found in the synced folder on this PC' (($lp -match '^plain=C:\\Some Folder\\Book\.xlsx ## found=\\Team standards\.xlsx ##') -and ($lp -match '## choose=The tools now use Team standards\.xlsx')) $lp
        Check '1.11.0: one that is not synced is refused with the reason, and the workbook in use stays' (($lp -match '## missing=That workbook is kept in OneDrive or SharePoint, and its copy on this PC was not found in a synced folder\. Nothing was changed') -and ($lp -match '## kept=True$')) $lp
    }

    # 13. 0.8.0: PowerPoint tools on a deck the test makes (handed to the tools directly).
    [string]$deck = Join-Path $work 'Deck 0.8.pptx'
    [string]$deckCopy = Join-Path $work 'Deck 0.8 - delivery.pptx'
    Remove-Item $deck, $deckCopy -Force -ErrorAction SilentlyContinue
    Invoke-WordJob -Root $Root -Job {
        param($word)
        $doc = NewFrom $word $sample
        try {
            $m = RunW $word 'SKW_Test.TW_MakeDeck' $deck
            Check 'test deck made' ((Test-Path $deck) -and ($m -match 'slides=4')) $m
            $r = RunW $word 'SKW_Test.TW_Deck' 'SKP_DeckTextLeftovers'
            Check 'deck leftovers: notes, hidden slide, placeholder' ($r -like 'Notes 1, comments 0, hidden slides 1, placeholders [1-9]*') ($r.Substring(0, [Math]::Min(300, $r.Length)))
            $r = RunW $word 'SKW_Test.TW_Deck' 'SKP_DeckBannedPhrases'
            Check 'deck banned phrases: utilize on slide 1' (($r -match '^[1-9]\d* banned') -and ($r -match '\| 1 \| Slide \| utilize \| use \|')) ($r.Substring(0, [Math]::Min(300, $r.Length)))
            $r = RunW $word 'SKW_Test.TW_Deck' 'SKP_DeckAcronymCheck'
            Check 'deck acronyms: RFP spelled out on slide 1 and on the team list' (($r -match 'text only') -and ($r -match '\| RFP \| 2 \| 1 \| slide 1 \| Yes \| Request for Proposal \|')) ($r.Substring(0, [Math]::Min(500, $r.Length)))
            $r = RunW $word 'SKW_Test.TW_Deck' 'SKP_DeckFontAudit'
            Check 'deck fonts: Arial not allowed' ($r -match 'Not allowed \| Arial') ($r.Substring(0, [Math]::Min(300, $r.Length)))
            $r = RunW $word 'SKW_Test.TW_FontsWith' "$heron|SKP_DeckFontAudit"
            Check '1.70.0 (E22): fonts in a deck, with the app''s own workbook: the Fonts allowed tab is read' (($r -match '(?<!Not )[Aa]llowed \| Arial') -and ($r -match 'Not allowed \| (?!Arial|Georgia)\w') -and ($r -match 'not on the Fonts allowed list') -and ($r -notmatch 'no Fonts allowed list') -and ($r -notmatch '\+m[jn]-')) ($r.Substring(0, [Math]::Min(400, $r.Length)))
            $r = RunW $word 'SKW_Test.TW_Deck' 'SKP_DeckSmallText'
            Check 'deck small text: the 8 pt footnote' (($r -like '1 piece(s) of text under 10 pt*') -and ($r -match 'Tiny Arial footnote')) ($r.Substring(0, [Math]::Min(300, $r.Length)))
            $r = RunW $word 'SKW_Test.TW_Deck' 'SKP_DeckAltTextAudit'
            Check 'deck alt text: the picture without it' ($r -like '1 graphic(s), 1 without alt text*') ($r.Substring(0, [Math]::Min(300, $r.Length)))
            $r = RunW $word 'SKW_Test.TW_Deck' 'SKP_DeckOffSlideObjects'
            Check 'deck off-slide objects: the parked box' (($r -like '1 shape(s) off the slide*') -and ($r -match 'Wholly off the slide')) ($r.Substring(0, [Math]::Min(300, $r.Length)))
            $r = RunW $word 'SKW_Test.TW_Deck' 'SKP_DeckTitlesCheck'
            Check 'deck titles: one slide without, one sharing' ($r -like '1 slide(s) without a title, 1 sharing one*') ($r.Substring(0, [Math]::Min(300, $r.Length)))
            $r = RunW $word 'SKW_Test.TW_Deck' 'SKP_DeckEmptyPlaceholders'
            Check 'deck empty placeholders: the empty body' ($r -like '1 empty placeholder*') ($r.Substring(0, [Math]::Min(300, $r.Length)))
            $ly = RunW $word 'SKW_Test.TW_Layouts165'
            Check '1.65.0 (WM-6): Deck Layouts counts, gives a layout and takes out the unused in a copy; the open deck is as it was' (($ly -match '## totals=[^#]*4 slides\.') -and ($ly -match '## did: [^#]*1 slide has the layout') -and ($ly -match '## copy=True fewer=True ## same=True$') -and ($ly -notmatch 'ERROR')) $ly
            $r = RunW $word 'SKW_Test.TW_DeckCopy' $deckCopy
            Check 'deck delivery copy: hidden slide and notes gone, open deck unchanged' ((Test-Path $deckCopy) -and ($r -match '1 hidden slide') -and ($r -match 'notes on 1 slide') -and ($r -match 'copySlides=3 openSlides=4')) $r
        }
        finally { [void](RunW $word 'SKW_Test.TW_CloseDeck') }
        $doc.Close([ref]0)
    }

    # 14. 0.9.0: Excel tools on a workbook the test makes (handed to the tools directly).
    [string]$book = Join-Path $work 'Book 0.9.xlsx'
    [string]$bookCopy = Join-Path $work 'Book 0.9 - delivery.xlsx'
    Remove-Item $book, $bookCopy -Force -ErrorAction SilentlyContinue
    Invoke-WordJob -Root $Root -Job {
        param($word)
        $doc = NewFrom $word $sample
        try {
            $m = RunW $word 'SKW_Test.TW_MakeBook' $book
            Check 'test workbook made' ((Test-Path $book) -and ($m -match 'sheets=3')) $m
            $r = RunW $word 'SKW_Test.TW_Book' 'SKX_BookFormulaErrors'
            Check 'book formula errors: #DIV/0! and #N/A' (($r -like '2 cell(s) with an error*') -and ($r -match '#DIV/0!') -and ($r -match '#N/A')) ($r.Substring(0, [Math]::Min(300, $r.Length)))
            $r = RunW $word 'SKW_Test.TW_Book' 'SKX_BookBrokenNames'
            Check 'book broken names: BadName' (($r -like '1 broken name*') -and ($r -match 'BadName')) ($r.Substring(0, [Math]::Min(300, $r.Length)))
            $r = RunW $word 'SKW_Test.TW_Book' 'SKX_BookExternalLinks'
            Check 'book external links: none' ($r -like '0 linked workbook(s), 0 cell(s)*') ($r.Substring(0, [Math]::Min(200, $r.Length)))
            $r = RunW $word 'SKW_Test.TW_Book' 'SKX_BookHiddenContent'
            Check 'book hidden content: the hidden sheet and the hidden row' ($r -like 'Hidden sheets 1, sheets with hidden rows or columns 1,*') ($r.Substring(0, [Math]::Min(300, $r.Length)))
            $r = RunW $word 'SKW_Test.TW_Book' 'SKX_BookLeftovers'
            Check 'book leftovers: the note and the TBD cell' ($r -like 'Notes and comments 1, placeholders 1*') ($r.Substring(0, [Math]::Min(300, $r.Length)))
            $r = RunW $word 'SKW_Test.TW_Book' 'SKX_BookBannedPhrases'
            Check 'book banned phrases: utilize in A2' (($r -like '1 banned phrase*') -and ($r -match '\| Pricing \| A2 \| utilize \| use \|')) ($r.Substring(0, [Math]::Min(300, $r.Length)))
            $r = RunW $word 'SKW_Test.TW_Book' 'SKX_BookAcronymCheck'
            Check 'book acronyms: RFP spelled out and on the team list' (($r -match 'text only') -and ($r -match '\| RFP \| 1 \| Pricing!A2 \| Yes \| Yes \| Request for Proposal \|')) ($r.Substring(0, [Math]::Min(400, $r.Length)))
            $r = RunW $word 'SKW_Test.TW_Book' 'SKX_BookFontAudit'
            Check 'book fonts: Arial not allowed' ($r -match 'Not allowed \| Arial') ($r.Substring(0, [Math]::Min(300, $r.Length)))
            $r = RunW $word 'SKW_Test.TW_FontsWith' "$heron|SKX_BookFontAudit"
            Check '1.70.0 (E22): fonts in a workbook, with the app''s own workbook: the Fonts allowed tab is read' (($r -match '(?<!Not )[Aa]llowed \| Arial') -and ($r -match 'Not allowed \| (?!Arial|Georgia)\w') -and ($r -match 'not on the Fonts allowed list') -and ($r -notmatch 'no Fonts allowed list')) ($r.Substring(0, [Math]::Min(400, $r.Length)))
            $r = RunW $word 'SKW_Test.TW_Book' 'SKX_BookMergedCells'
            Check 'book merged cells: A10:B10' (($r -like '1 merged area*') -and ($r -match 'A10:B10')) ($r.Substring(0, [Math]::Min(300, $r.Length)))
            $r = RunW $word 'SKW_Test.TW_Book' 'SKX_BookCheck'
            Check '1.7.0, 1.71.0: Book Check runs the eleven workbook checks into one report' (($r -like '11 check(s) run, * with findings*') -and ($r -match '## Book Check / ') -and ($r -match '\| Formula errors \|') -and ($r -match '\| Merged cells \| 1 merged area') -and ($r -notmatch 'Could not run')) ($r.Substring(0, [Math]::Min(700, $r.Length)))
            $r = RunW $word 'SKW_Test.TW_Book171'
            Write-Output "BOOK171: $r"
            Check '1.71.0 (E28): Book Check finds a number typed at the end of a column of formulas and a formula that reads an empty place, and nothing else' (($r -match '## slips=2 slip\(s\): 1 typed over a formula, 1 reading an empty place\.') -and ($r -match '\| Schedule B \| E7 \| A typed number') -and ($r -match '\| Schedule B \| E9 \| Reads Schedule B!Z99, an empty cell in an empty column')) $r
            Check '1.71.0 (E28): with the customer''s form open too, the row added and the row missing are listed; without it, it says how' (($r -match '^alone=Not compared: ') -and ($r -match '## form=4 row\(s\) differ from ') -and ($r -match '## two=8 row\(s\) differ from ([^,]+), ([^,]+?)\. names=(\1, \2|\2, \1)') -and ($r -match '\| A11 \| Not on the customer''s form \| 0003A \(2\) \|') -and ($r -match '\| Not on the customer''s form \| 0004A \|') -and ($r -match '\| A8 \| Not on the customer''s form \| 0002A \(2\) \|') -and ($r -match '\| On the customer''s form, missing here \| 0007A \|') -and ($r -notmatch 'ERROR')) $r
            $r = RunW $word 'SKW_Test.TW_BookCopy' $bookCopy
            Check 'book delivery copy: note gone in the copy, still in the open workbook' ((Test-Path $bookCopy) -and ($r -match 'copyComments=0 openComments=1')) $r
        }
        finally { [void](RunW $word 'SKW_Test.TW_CloseBook') }
        $doc.Close([ref]0)
    }
    # 15. 0.10.0: three kinds of macro, filters, badges, the two questions, the link strip and its states.
    [string]$effort = Join-Path $work 'Effort A'
    Remove-Item $effort -Recurse -Force -ErrorAction SilentlyContinue
    Invoke-WordJob -Root $Root -Job {
        param($word)
        $d = OpenDoc $word $sample
        try {
            $su = TR $word 'T_SkSetup'
            Check 'mark built, needs rules, needs template, not related; save' (($su -match 'built=Module1\.ShowHiddenText') -and ($su -match 'needs=Module2\.WriteTestMarker') -and ($su -match 'needsT=Module1\.UpdateAllFields') -and ($su -match '\| Saved to')) $su
            $k = TR $word 'T_SkKinds'
            Check 'kinds kept in the catalog; tools prefilled (built or not related)' (($k -match 'ShowHiddenText=Built for Stationkeeper;') -and ($k -match 'WriteTestMarker=Needs Stationkeeper data: rules;') -and ($k -match 'StyleInspector=Built for Stationkeeper;') -and ($k -match 'FitAllTables=Not related;') -and ($k -match 'BookCheck=Built for Stationkeeper;') -and ($k -match 'DeckDeliveryCopy=Not related;') -and ($k -match 'xml has stationkeeper=True')) $k

            $l = TR1 $word 'T_SkLink' ''
            Check 'link: not linked' ($l -like 'Not linked*') $l
            [void](TR1 $word 'T_SkAskPref' '1')
            $mn = TR $word 'T_SkMenu'
            Write-Output "MENU0: $mn"
            Check 'menu link strip: not linked, Link the effort''s folder, legend (1.28.0 words)' (($mn -match 'LINK The effort''s folder: not linked / Not linked\.') -and ($mn -match 'button=Link the Effort''s Folder\.\.\. unlink=False') -and ($mn -match 'legend=<o> SK  built for Stationkeeper, works alone +<f> SK  needs the effort''s folder')) ''
            Check '1.16.0: one row of filters; the first is Application: All, Word, Excel, PowerPoint' (($mn -match 'SHOW=All\|Word\|Excel\|PowerPoint ##') -and ($mn -match 'filters=True')) ''
            Check '1.16.0: each application lists its own macros, and together they are the whole list' (($mn -match '## APP=PowerPoint (\d+): \[[^#]*; Excel (\d+):[^#]*; Word (\d+): \[[^#]*; All (\d+): \[') -and ([int]$Matches[1] -gt 0) -and ([int]$Matches[3] -gt [int]$Matches[1]) -and ([int]$Matches[1] + [int]$Matches[2] + [int]$Matches[3] -eq [int]$Matches[4])) ''
            Check '1.16.0: sort by Name or by Category; What it affects is no longer a filter' (($mn -match '## SORT=Category\|Name\|Most used\|Recent -> Name: \[') -and ($mn -match '## SORT2=Category\|Name\|Most used\|Recent -> Category: \[')) ''
            Check '1.16.0: the menu names the Global Standards and this effort''s standards on two lines, each with its own Choose, above the effort data link' ($mn -match 'STD=Global Standards: [^|]+ \| This effort''s standards: [^|]+ \| Choose\.\.\./Choose\.\.\./Clear clear=(True|False) \| order=True') ''
            Check '1.13.1: the menu opens compact, its border can be dragged, and every control stays inside at any size' (($mn -match '## SIZE=w=500 h=600 list=\d+ inside=all cols=\d+ pt;34 pt;0 pt sizable=True') -and ($mn -match '\|\| wide: w=800 h=620 grew=True list=\d+ inside=all band=True cols=\d+ pt;34 pt;84 pt') -and ($mn -match '\|\| small: w=460 h=540 inside=all')) $mn
            Check 'filter Stationkeeper: tools with outlined badge, own macros left out' (($mn -match 'STATIONKEEPER \d+:[^|]*\[Style Inspector SK-\]') -and ($mn -match 'STATIONKEEPER \d+:[^|]*\[Fit All Tables\]') -and ($mn -notmatch 'STATIONKEEPER \d+:[^|]*Fit Tables To Margins')) ''
            Check 'filter Other: own macros only' (($mn -match 'OTHER \d+:[^|]*\[Fit Tables To Margins\]') -and ($mn -notmatch 'OTHER \d+:[^|]*(SK-|SK\+|Style Inspector)')) ''
            Check 'built, not linked: the gentle question' ($mn -match 'GATE built: ask \| Built for Stationkeeper \| This is built for Stationkeeper but is still functional\. Would you like to run it\?[^|]*\| buttons: Run It, Link the Effort''s Folder\.\.\., Cancel \| Don''t ask again') ''
            Check 'needs data, not linked: says what and where, offers the picker' ($mn -match 'GATE needs: needs \| Needs the effort''s folder \| This macro is used with the Stationkeeper application\. Please point to your effort''s folder\.[^|]*It needs the effort rules\.[^|]*Stationkeeper Data\\rules\\rules\.json[^|]*Right now: Not linked\.[^|]*\| buttons: Point to the Effort''s Folder\.\.\., Cancel \|\|') ''
            Check 'not related: runs with no question' ($mn -match 'GATE none: run') ''
            $t1 = TR1 $word 'T_SkTestOne' 'Module2.WriteTestMarker'
            Check 'test run skips a needs-data macro when not linked' ($t1 -like 'Skipped: it needs the effort''s folder. Not linked*') $t1
            [void](TR1 $word 'T_SkAskPref' '0')
            $mn = TR $word 'T_SkMenu'
            Check 'Don''t ask again: built runs with no question' ($mn -match 'GATE built: run') ''
            [void](TR1 $word 'T_SkAskPref' '1')

            $l = TR1 $word 'T_SkLink' (Join-Path $work 'No Such Effort')
            Check 'link: folder missing' ($l -like 'Folder missing*') $l
            $l = TR1 $word 'T_SkLink' $work
            Check 'link: no data yet' ($l -like 'No data yet*') $l
            $md = TR1 $word 'T_SkMakeData' "$effort|current"
            $l = TR1 $word 'T_SkLink' $effort
            Check 'link: current, rules present, effort named' (($l -like 'Current | parts=rules | rev=15 | effort=Effort A*') -and ($l -match 'by tester')) "$l ;; $md"
            $l2 = TR1 $word 'T_SkLink' (Join-Path $effort 'Stationkeeper Data')
            Check 'link: picking the Stationkeeper Data folder itself works too' ($l2 -like 'Current*') $l2
            $ls = TR1 $word 'T_SkLinkShown' (Join-Path $effort 'Stationkeeper Data')
            Check '1.28.0 (M6): with the Stationkeeper Data folder linked, the strip names the effort''s folder above it, and a picked Stationkeeper Data folder is kept as its effort''s folder' (($ls -match '^line=The effort''s folder: Current  \|  [^|]*\\Effort A \| ') -and ($ls -notmatch 'Effort A\\Stationkeeper Data \|') -and ($ls -match ' \| of=C:\\x\\Effort Q;C:\\x\\Effort Q;C:\\x\\Effort Q;C:\\$')) $ls
            [void](TR1 $word 'T_SkLink' $effort)
            $mn = TR $word 'T_SkMenu'
            Write-Output "MENU1: $mn"
            Check 'menu link strip: current, Change, Unlink' (($mn -match 'LINK The effort''s folder: Current  \|  ') -and ($mn -match 'Effort A, revision 15, saved') -and ($mn -match 'button=Change\.\.\. unlink=True')) ''
            Check 'linked: built and needs-rules run with no question' (($mn -match 'GATE built: run') -and ($mn -match 'GATE needs: run')) ''
            Check 'linked, part missing: needs-template says the template is missing' ($mn -match 'GATE needsT: needs \| Needs the effort''s folder \| [^|]*Right now: This effort''s Stationkeeper Data has no effort template yet\.') ''
            [void](TR1 $word 'T_SkMakeData' "$effort|incomplete")
            $l = TR1 $word 'T_SkLink' $effort
            Check 'link: incomplete when rules.json is a revision behind' (($l -like 'Incomplete*') -and ($l -match 'rules/rules\.json \(revision 14\)')) $l
            [void](TR1 $word 'T_SkMakeData' "$effort|stale")
            $l = TR1 $word 'T_SkLink' $effort
            Check 'link: stale after 72 hours' (($l -like 'Stale*') -and ($l -match 'saved 5 days ago')) $l
            [void](TR1 $word 'T_SkMakeData' "$effort|bad")
            $l = TR1 $word 'T_SkLink' $effort
            Check 'link: a manifest that is not Stationkeeper''s' ($l -like 'Unreadable*') $l
        }
        finally { [void](TR1 $word 'T_SkLink' '') }
        $d.Close([ref]0)
    }

    # 16. 1.0.0: the tools read the linked effort's rules first, keep a local copy, and fall back to it.
    [string]$effB = Join-Path $work 'Effort B'
    Remove-Item $effB, "$effB moved" -Recurse -Force -ErrorAction SilentlyContinue
    Invoke-WordJob -Root $Root -Job {
        param($word)
        $doc = NewFrom $word $sample
        try {
            [void](TR $word 'T_SkClearCache')
            [void](TR1 $word 'T_SkLink' '')
            $r = RunW $word 'SKW_Test.TW_Rules'
            Check 'not linked: the tools read the standards workbook as before' (($r -match '^note=Standards: Team standards\.xlsx \|') -and ($r -match 'caption=Caption \|') -and ($r -match 'banned=utilize,in order to,and/or \|') -and ($r -match 'placeholders=10 \|')) $r
            [void](TR1 $word 'T_SkPublish' "$effB|3|3|Effort Caption")
            [void](TR1 $word 'T_SkLink' $effB)
            $r = RunW $word 'SKW_Test.TW_Rules'
            Write-Output "RULES3: $r"
            Check 'linked: the effort''s rules come first, stamped on reports' ($r -match '^note=Rules: effort Effort B rev 3, then Team standards\.xlsx \|') $r
            Check 'effort settings win one by one; unset ones come from the workbook' (($r -match 'caption=Effort Caption \|') -and ($r -match 'table=Table \|') -and ($r -match 'firstrow=Yes \|')) ''
            Check 'an effort list replaces the sheet, even an empty one' (($r -match 'banned=leverage \|') -and ($r -match 'placeholders=0 \|')) ''
            Check 'a list the effort does not set stays from the workbook' ($r -match 'acronyms=1 \|') ''
            Check 'the effort''s template and dictionary come from the local copy' (($r -match 'source=[^|]*\\Effort cache\\r3\\templates\\effort\.dotx \|') -and ($r -match 'dic=[^|]*\\Effort cache\\r3\\dictionaries\\effort\.dic$')) ''
            $at = TR $word 'T_SkAttachFile'
            Check '1.2.0: a team macro gets a copy of the template to attach, never Stationkeeper''s own file' (($at -match '^file=[^|]*\\Stationkeeper Tools\\Attach\\[0-9A-F]{8}-r3\\effort\.dotx \|') -and ($at -match 'same=True') -and ($at -match 'live=False')) $at
            $c = RunW $word 'SKW_Test.TW_Cache'
            Check 'local copy: one revision folder' ($c -eq 'folders: r3 | root=r3') $c
            $b = RunW $word 'SKW_Test.TW_EffortBanned'
            Write-Output "BANNED: $($b.Substring(0, [Math]::Min(500, $b.Length)))"
            Check 'tools follow the effort: its banned phrase caught, the workbook''s not; reports stamped' (($b -match 'against 1 banned phrase') -and ($b -match 'comment=[^#]*EF-1') -and ($b -notmatch 'PL-0') -and ($b -match 'report=[^#]*Rules: effort Effort B rev 3')) ''

            [void](TR1 $word 'T_SkPublish' "$effB|4|3|Caption Four")
            $r = RunW $word 'SKW_Test.TW_Rules'
            Check 'mid-save: the last complete copy is used, and the report says so' (($r -match '^note=Rules: effort Effort B rev 3 \(last complete copy: incomplete\)') -and ($r -match 'caption=Effort Caption \|')) $r
            $lf = TR $word 'T_SkLinkFiles'
            Check 'menu: incomplete, but needs-data macros can use the copy' (($lf -like 'Incomplete | cached=True | parts=rules,template,dictionary | rules file=*\Effort cache\r3\rules\rules.json |*') -and ($lf -match 'last complete copy \(revision 3\)')) $lf
            [void](TR1 $word 'T_SkPublish' "$effB|5|5|Effort Caption 5")
            $r = RunW $word 'SKW_Test.TW_Rules'
            Check 'a new revision is picked up on the next run, no reopening' (($r -match '^note=Rules: effort Effort B rev 5, then') -and ($r -match 'caption=Effort Caption 5 \|')) $r
            $c = RunW $word 'SKW_Test.TW_Cache'
            Check 'local copy: the old revision folder is removed' ($c -eq 'folders: r5 | root=r5') $c
            [void](RunW $word 'SKW_Test.TW_RenameFolder' "$effB|$effB moved")
            $r = RunW $word 'SKW_Test.TW_Rules'
            $lf = TR $word 'T_SkLinkFiles'
            [void](RunW $word 'SKW_Test.TW_RenameFolder' "$effB moved|$effB")
            Check 'out of reach (offline, sync off): the last complete copy is used' (($r -match '^note=Rules: effort Effort B rev 5 \(last complete copy: folder missing\)') -and ($r -match 'caption=Effort Caption 5 \|') -and ($lf -like 'Folder missing | cached=True*')) "$r ;; $lf"
            [void](TR1 $word 'T_SkPublish' "$effB|6|6|Effort Caption 5|tt")
            $et = RunW $word 'SKW_Test.TW_EffortTables' $appStd
            Write-Output "EFFORTTABLES: $et"
            Check '1.9.1: with an effort linked that publishes table types, the looks and the table types still come from the Global Standards workbook' ($et -match '^linked=True effort types=True app=True types=4 first=std ##') $et
            Check '1.9.1: the report says an effort is linked and may differ from the Global Standards' ($et -match 'An effort is linked \(Effort B\): its own standards workbook was not found beside the document or pointed to, so these are the Global Standards and the effort may differ\.') $et
            # 1.43.0 (TE1, TE2, TE4 of the technical editing direction): the Style sheet's lists from the effort, Keep Together, capitals.
            [void](TR1 $word 'T_SkPublish' "$effB|7|7|Effort Caption 5|te")
            $te = RunW $word 'SKW_Test.TW_TechEdit143'
            Write-Output "TECHEDIT143: $te"
            Check '1.43.0 (TE1): Technical Edit Lists names each list, its count and that it comes from the linked effort; the rule switches are read' (($te -match '^lists=Style terms 1, Known words 1, Edit rules 2, Keep together 3, Proper nouns 1\.') -and ($te -match '## report=[^#]*The effort Effort B, revision 7') -and ($te -match '## rules=True/False') -and ($te -notmatch 'ERROR')) $te
            Check '1.43.0 (TE2): Keep Together finds eight groups, nothing ticked; the effort''s document name, acronym and term come first' (($te -match '## kt: 12 place\(s\) a line could break where it should not\.') -and ($te -match 'groups=unit\|Numbers and units \(2\)\|2\|0 ; init\|Initials \(1\)\|1\|0 ; enum\|Enumerators \(1\)\|1\|0 ; ell\|Ellipses \(1\)\|1\|0 ; part\|Numbered parts \(4\)\|4\|0 ; acr\|Acronyms with a space or slash \(1\)\|1\|0 ; doc\|Document names \(1\)\|1\|0 ; list\|Keep together list \(1\)\|1\|0')) $te
            Check '1.43.0 (TE2): the window opens with nothing ticked and Join off; a group opens to its places with page and words; Show selects one' (($te -match '## first: all=False [^#]*open=Numbers and units: each place rows=\[10 kg / 1 / .*?= False\]\[5 MHz / 1 / .*?= False\][^#]*join=False') -and ($te -match '## parts: [^#]*\[Section L\.4 / 1 /[^#]*\[Figure 3 / 1 /[^#]*\[Vol\. II / 1 /') -and ($te -match '## show: [^#]*status=Shown: 10 kg \(page 1\)\.')) $te
            Check '1.43.0 (TE2): Join makes the spaces non-breaking and keeps the slash with the next word, as plain edits (no tracked change), in one Undo' (($te -match '## join: [^#]*status=Joined 12 place\(s\): [^#]*\. 13 space\(s\) made non-breaking and 1 slash\(es\) kept with the next word, as plain edits\. One Ctrl\+Z puts them back\.') -and ($te -match '## after: nbsp=13 zwj=1 revs=0 left=0') -and ($te -match '## undone: nbsp=0 zwj=0')) $te
            Check '1.43.0 (TE2): a document changed after the list was made is not joined' ($te -match '## changed: The document changed since the list was made, so it is made again and nothing was joined\.') $te
            Check '1.43.0 (TE4): the capitals rule finds Program, the Section and Schedule; not a name, a numbered part, a proper noun, a heading, a table or a word always capitalized' ($te -match '## caps=Program,Section,Schedule,Report ##') $te
            Check '1.43.0 (TE4): Fix Capitals makes them lower case as tracked changes, each with a comment naming the rule' (($te -match '## fix: Made 3 capital\(s\) lower case as tracked changes, each with a comment naming the rule\.') -and ($te -match '## fixed: revs=\d+ comments=3 note=Capitals: lower case mid-sentence\.[^#]*Was: Program') -and ($te -match 'text=[^#]*Our program will grow in Section L\.4 and the section below\.')) $te
            Check '1.43.0 (TE4): Make Lower Case Here takes the word at the cursor; Add as a Proper Noun writes it for the app and the rule leaves it alone' (($te -match '## here: Made lower case as a tracked change: report\. One Ctrl\+Z undoes it\.') -and ($te -match '## proper: Schedule: added as a proper noun\.') -and ($te -match '## file=format=1 word=Schedule') -and ($te -match '## caps2=Program,Section,Report ##')) $te
            # 1.45.0 (RU4 of the rules direction): the Rules list from the effort; its on/off wins over the style sheet's.
            [void](TR1 $word 'T_SkPublish' "$effB|8|8|Effort Caption 5|ru")
            $ru = RunW $word 'SKW_Test.TW_Rules145'
            Write-Output "RULES145: $ru"
            Check '1.45.0 (RU4): the Rules tab turns capitals off over the style sheet''s on; a value rule and an unlisted rule stay on' ($ru -match '^on=False/True/True ##') $ru
            Check '1.45.0 (RU4): Fix Capitals checks nothing when Rules turns it off, and says where' ($ru -match '## fix: The capitals rule is off for this effort \(Stationkeeper: Rules, Writing\), so nothing was checked\.') $ru
            Check '1.45.0 (RU4): Rules in Use lists each rule with its value, on and source, from the linked effort' (($ru -match '## said=3 rules from [^#]*Effort B[^#]*, 1 off\.') -and ($ru -match '## report=[^#]*Rules in Use') -and ($ru -match 'Body text size') -and ($ru -notmatch 'ERROR')) $ru
            # 1.46.0 (M-TF, app 4.249.0): Mark Wrong Forms comments each Never write form from the effort's Wall of Truth.
            [void](TR1 $word 'T_SkPublish' "$effB|9|9|Effort Caption 5|tf")
            $tf = RunW $word 'SKW_Test.TW_WrongForms146'
            Write-Output "WRONGFORMS146: $tf"
            Check '1.46.0 (M-TF): the right forms come from the linked effort; only capitals differ is incorrect letter case, else misspelling' (($tf -match '^rules=2 case=True/False note=Write PoP: incorrect letter case\. \| Write Kestrel Ground Station: misspelling\.') -and ($tf -notmatch 'ERROR')) $tf
            Check '1.46.0 (M-TF): POP and Pop are found as written, never PoP, POPULAR or pop; a misspelling in any capitals; in reading order' ($tf -match '## places=\[POP>PoP\]\[Pop>PoP\]\[Kestral Ground Station>Kestrel Ground Station\]\[kestral ground station>Kestrel Ground Station\] read=2') $tf
            Check '1.46.0 (M-TF): a comment on each, the text not changed; run again adds none; one Undo takes them off' (($tf -match '## mark: Marked 4 place\(s\) with a comment: POP \(1\), Pop \(1\), Kestral Ground Station \(1\), kestral ground station \(1\)\. The text was not changed\.') -and ($tf -match '## comments=4 revs=0 first=POP:Write PoP: incorrect letter case\. scopes=\[POP\]\[Pop\]\[Kestral Ground Station\]\[kestral ground station\]') -and ($tf -match '## again: Every wrong form here already has its comment \(4\)\. Nothing was added\. comments=4') -and ($tf -match '## undone=0 text=True')) $tf
            Check '1.46.0 (M-TF): a document with only right forms says so' ($tf -match '## clean: No wrong forms in this document''s text\. Checked 2 right form\(s\)') $tf
            # 1.50.0 (TE5 to TE7 of the technical editing direction, "Later groups"): Fix Dashes and Numbers, Fix List Punctuation, Fix Heading Case.
            [void](TR1 $word 'T_SkPublish' "$effB|10|10|Effort Caption 5|te5")
            $tf = RunW $word 'SKW_Test.TW_TeFix150'
            Write-Output "TEFIX150: $tf"
            Check '1.50.0 (TE5): the rules'' values come from the linked effort''s Rules list' ($tf -match '^values=Closed em dash/US; U\.S\./Sentence case ##') $tf
            Check '1.50.0 (TE5, TE6): Fix Dashes and Numbers finds seven groups, nothing ticked; FAR 52.212-4 is not a range' (($tf -match '## tf: 10 place\(s\) to fix in dashes, numbers, hyphens and units\.') -and ($tf -match 'groups=dash\|Break dashes \(1\)\|1\|0 ; range\|Number ranges \(2\)\|2\|0 ; punct\|e\.g\., quotation marks and US \(2\)\|2\|0 ; pref\|Prefixes \(1\)\|1\|0 ; comp\|-ly words and compounds \(2\)\|2\|0 ; usym\|Unit symbols \(1\)\|1\|0 ; unum\|Numbers before units \(1\)\|1\|0 ##')) $tf
            Check '1.50.0 (TE5): the window opens with nothing ticked and Fix off, in the Stationkeeper look' (($tf -match '## first: all=False [^#]*join=False') -and ($tf -match '## brand: [^#]*modeless') -and ($tf -notmatch 'ERROR')) $tf
            Check '1.50.0 (TE5, TE6): Fix makes the ticked changes as plain edits (no tracked change); one Undo puts them back' (($tf -match 'status=Fixed 10 place\(s\): Break dashes 1, Number ranges 2, e\.g\., quotation marks and US 2, Prefixes 1, -ly words and compounds 2, Unit symbols 1, Numbers before units 1, as plain edits\. One Ctrl\+Z puts them back\.') -and ($tf -match '## after: revs=0 text=[^#]*from 5 to 8 weeks\. We reuse the models, e\.g\., the highly reliable one, with real-time data\. The array weighs 5 kg and 2 kg extra\. The US office and the US team met\. FAR 52\.212-4 stays\.') -and ($tf -notmatch 'after: [^#]*(tests -- each|Pages 10-20)') -and ($tf -match '## undone: True')) $tf
            Check '1.65.0: the number of a table or a figure is not a range (Table 2-1, Figures 2-2 to 2-4)' ($tf -match '## after: [^#]*FAR 52\.212-4 stays\. See Table 2-1 and Figures 2-2 to 2-4\.') $tf
            Check '1.50.0 (TE5): a document changed after the list was made is not fixed' ($tf -match '## changed: The document changed since the list was made, so it is made again and nothing was fixed\.') $tf
            Check '1.50.0 (TE6): Fix List Punctuation: capitals tracked with comments, end marks and the lead-in colon plain, Chicago''s period only on sentences' (($tf -match '## lists=6 ##') -and ($tf -match '## lfix: Made 6 change\(s\) in the lists \(rule: Period only on sentences\)\.') -and ($tf -match '## lafter: revs=True comments=3 track=True text=The plan has three parts: / Survey the site / Map the shore / Report the findings / Each part')) $tf
            Check '1.50.0 (TE7): Fix Heading Case: each level in the case Rules gives it, tracked with a comment; numbered parts, proper nouns and capitals-only headings kept' (($tf -match '## cased=Scope of the work ##') -and ($tf -match '## hfix: Changed the case in 3 heading\(s\) as tracked changes') -and ($tf -match '## hafter: revs=True comments=3 note=Headings: Heading 1 in title case') -and ($tf -match 'text=Kestrel Survey Plan Overview / Scope of the work / 2\.1 Section L\.4 of the Plan / The Kestrel team wrote the plan\. / SUMMARY OF CHANGES')) $tf
            # 1.51.0 (RF1 of the rules direction, his card 2026-12-20 16:35 MT "Yes, macros flag on every run"): rules set for the effort.
            [void](TR1 $word 'T_SkPublish' "$effB|11|11|Effort Caption 5|rf")
            $rf = RunW $word 'SKW_Test.TW_RulesSet151'
            Write-Output "RULESSET151: $rf"
            Check '1.51.0 (RF1): the linked effort''s rules set for the effort are named, with the standard each departs from' ($rf -match '^note=2 rule\(s\) set for this effort: Break dash: Spaced en dash \(standard: Closed em dash\); A list of three or more takes a comma before and or or: Set aside as the customer asks \(RFP L\.3\) \(standard: Followed\)\. ##') $rf
            Check '1.51.0 (RF1): every run''s message names them before its result; the value in force is the effort''s' (($rf -match '## say=2 rule\(s\) set for this effort: [^#]* /  / Done\. ##') -and ($rf -match '## value=Spaced en dash ##')) $rf
            Check '1.51.0 (RF1): Rules in Use lists the rules set for the effort first, and says how many' (($rf -match '## said=3 rules from [^#]*Effort B[^#]*, 1 off, 2 set for this effort\.') -and ($rf -match 'Set for effort') -and ($rf -match 'Yes \(standard: Closed em dash\)') -and ($rf -notmatch 'ERROR')) $rf
            # 1.53.0: a Never write form with a caret (in^3 for in3 raised) is found and marked; Find no longer reads ^3 as a code.
            [void](TR1 $word 'T_SkPublish' "$effB|12|12|Effort Caption 5|tfc")
            $tc = RunW $word 'SKW_Test.TW_WrongFormsCaret153'
            Write-Output "WRONGFORMSCARET153: $tc"
            Check '1.53.0: in^3 and m^2 are found as written, cm^2 is not m^2, the right in3 is not marked' (($tc -match '^places=\[in\^3>True\]\[m\^2>True\] read=2') -and ($tc -notmatch 'ERROR')) $tc
            Check '1.53.0: Mark Wrong Forms comments both, changes no text' (($tc -match '## mark: Marked 2 place\(s\) with a comment: in\^3 \(1\), m\^2 \(1\)\. The text was not changed\.') -and ($tc -match '## comments=2 revs=0 scopes=\[in\^3\]\[m\^2\] text=True')) $tc
            # 1.54.0 (M-UP, with Stationkeeper 4.279.0): Fix Dashes and Numbers' Unit powers group sets the power superscript.
            $up = RunW $word 'SKW_Test.TW_UnitPowers154'
            Write-Output "UNITPOWERS154: $up"
            Check '1.54.0 (M-UP): Unit powers lists in^3, s^-1 and a table''s ft^2; x^2 and m^ 2 are left alone' (($up -match 'upow\|Unit powers \(3\)\|3\|0') -and ($up -notmatch 'ERROR')) $up
            Check '1.54.0 (M-UP): Fix drops the ^ and sets the power superscript, as plain edits; one Undo puts them back' (($up -match '## fix: Fixed 3 place\(s\): Unit powers 3, as plain edits\.') -and ($up -match 'holds 40 in3 of fuel at 3 s-1\. Solve x\^2 \+ 1 and m\^ 2\.') -and ($up -match 'Bay 5 ft2') -and ($up -match '## sup=\[in=False,3=True\]\[-1=True\]\[ft2=True\]') -and ($up -match '## undone=True')) $up
            # 1.56.0 (PL-2, PL-3, with Stationkeeper 4.301.0): Fit to Page Limit.
            [void](TR1 $word 'T_SkPublish' "$effB|13|13|Effort Caption 5|pl")
            $pf = RunW $word 'SKW_Test.TW_PageFit156'
            Write-Output "PAGEFIT156: $pf"
            Check '1.56.0: a limit finds its volume by the file name, never another volume' (($pf -match '^match=2/3/0/True/False/True ##') -and ($pf -notmatch 'ERROR')) $pf
            Check '1.56.0 (PL-2): the report offers body size (RFP minimum 11) and paragraph space (no RFP rule), not line spacing already at the minimum; it changes nothing' (($pf -match '## scan=\[\] ## same=True ## fixes=body size\|Body text size\|12 pt, to 11 pt\|Font size: 11 point or larger \(L\.3\)\|[^|]*\|0 ; body after\|Space between paragraphs\|12 pt, to 6 pt\|No RFP rule found\|[^|]*\|0 ##') -and ($pf -match '## off=Not offered: body text line spacing is already at the RFP''s minimum, single\.')) $pf
            Check '1.56.0 (PL-2): the cover is not counted, text smaller than the RFP allows is listed, sections stand against their budgets, a second count is the same' (($pf -match '## notcounted=[^#]*Not counted: cover \(1\)\. Set in the app''s Submission Check\.') -and ($pf -match '## hand=[^#]*Smaller than the RFP allows \(10 pt\)') -and ($pf -match '## sections=Technical Approach\|[\d.]+\|2\|[\d.]+ over ; Management Approach\|') -and ($pf -match '## steady=True')) $pf
            Check '1.56.0 (PL-2): one line onto a page past the limit reads over the limit, never at it' ($pf -match '## spill=Volume I: 3\.1 of 3 pages \(0\.1 over\)/True/5 ##') $pf
            Check '1.56.0 (PL-2): the window opens with nothing ticked and Tighten Ticked off, in the Stationkeeper look' (($pf -match '## first: top=Volume I: [\d.]+ of 3 pages \([\d.]+ over\) [^#]*= False\][^#]*= False\][^#]*join=False undo=False') -and ($pf -match '## brand: [^#]*modeless')) $pf
            Check '1.56.0 (PL-3): Tighten Ticked changes the whole volume, not the hand-set 10 pt paragraph or the styles based on it, and Word counts fewer pages; the PDF has the same pages' (($pf -match '## tighten: [^#]*status=[\d.]+ to [^#]*Counted again by Word\. 2 fixes saved [\d.]+\.') -and ($pf -match '## v1= ?11/ ?6/') -and ($pf -match ' hand10=10 less=True revs=0 ## pdf=True')) $pf
            $v0 = if ($pf -match '## v0= ?12/ ?12/([^#]*) ##') { $Matches[1] } else { 'none' }
            Check '1.56.0 (PL-3): Heading 1 and Header keep their own values' ($pf.Contains("/ 6/$v0 hand10")) $pf
            Check '1.56.0 (PL-3): Undo Last Fix twice puts every value and the count back' (($pf -match '## undo1: [^#]*Undone: Space between paragraphs\.') -and ($pf -match '## undo2: [^#]*Undone: Body text size\.') -and ($pf -match '## back=True/True/0')) $pf
            Check '1.56.0 (PL-3): after an edit Undo Last Fix keeps the edit; a changed document is not tightened' (($pf -match '## one: True ## editedundo: The document was edited after this fix[^#]*kept=True') -and ($pf -match '## changed: The document changed since the list was made[^#]*after=14')) $pf
            Check '1.56.0: the last count is kept for the app' ($pf -match '## file=\{"format": 1, "counts": \[.*"volume": "Volume I", "pages": [\d.]+, "limit": 3, "limit_by": "only limit", "at": "') $pf
            # 1.59.0 (TW-1 to TW-3 of the technical editing direction, item 263, with Stationkeeper 4.341.0): one Technical Edit window.
            [void](TR1 $word 'T_SkPublish' "$effB|14|14|Effort Caption 5|tw")
            $tw = RunW $word 'SKW_Test.TW_TeWindow159'
            Write-Output "TEWINDOW159: $tw"
            Check '1.59.0 (TW-2): the window opens with nothing ticked and Fix off; a row for each rule in use, none for data rates, which are off' (($tw -match '## first: kinds=\[Doubled words 1/0/1\]') -and ($tw -match '## first: [^#]*\[Quotation marks and apostrophes 4/0/4\]') -and ($tw -match '## first: [^#]*\| fix=False') -and ($tw -notmatch 'first: [^#]*= True') -and ($tw -notmatch 'Data rates') -and ($tw -match '## brand: [^#]*modeless') -and ($tw -notmatch 'ERROR')) $tw
            Check '1.59.0 (TW-2): it says what was not checked' ($tw -match '## first: [^#]*notes=By Hand is from Copy Review of this draft, 2026-12-23 09:10\. 1 writing rule is off on Rules and not checked\.') $tw
            Check '1.59.0 (TW-3): By Hand comes from Copy Review of this draft, found again by its words; one not there any more says so' (($tw -match '## first: [^#]*\[By Hand //\]\[Passive voice 1/0/1\]\[Claims 1/1/0\]') -and ($tw -match '## hand=was reviewed ##') -and ($tw -match '## gone=[^#]*Not in the document any more')) $tw
            Check '1.59.0 (TW-2): Show takes the document to the place' ($tw -match '## show=" ##') $tw
            Check '1.59.0 (TW-1): Fix on quotation marks is a plain edit: doubles and apostrophes curl, a footnote too; an inch mark and a field''s code are kept' (($tw -match '## quotes: [^#]*status=Fixed 4 of 4: 0 tracked, 4 plain\.') -and ($tw -match '## quotes: [^#]*\[Quotation marks and apostrophes 4/4/0\]') -and ($tw -match '## qtext=revs=0 curly=4 inch=True field=True')) $tw
            Check '1.59.0 (TW-2): after a fix a kind with nothing found still says 0, never a blank' (($tw -match '## quotes: [^#]*\[Extra spaces 0/0/0\]') -and ($tw -notmatch '## quotes: [^#]*\[[^\]/]*[a-z.] /0/0\]')) $tw
            Check '1.59.0 (TW-1): words are tracked changes with a comment, marks plain, and Track Changes is put back' (($tw -match '## words: [^#]*status=Fixed 4 of 4: 2 tracked, 2 plain\.') -and ($tw -match '## wtext=revs=True comments=2 track=False text=[^#]*and the plan holds\. We keep seven crews, power, thermal, and data, on 9 kg\.')) $tw
            Check '1.59.0 (TW-2): one Undo puts a fix back' ($tw -match '## undone=True ##') $tw
            Check '1.59.0 (TW-2): a document changed after the list was made is not fixed' ($tw -match '## changed: The document changed since the list was made, so it is made again and nothing was fixed\.') $tw
            Check '1.59.0 (TW-1): a number touching its unit gets its space and a curly inch mark goes straight; the 1990s is left alone' ($tw -match '## units: Fixed 2 of 2: 0 tracked, 2 plain\.[^#]* text=In the 1990s it held 5 kg in 12in\. pipe\.') $tw
            Check '1.59.0 (TW-3): the report to the app has the draft, who and the counts, keeps other drafts, and holds no words of the document' (($tw -match '## file=\{"format": 1, "drafts": \{"[^"]+": \{"draft": "d7", "at": "\d{4}-\d\d-\d\dT\d\d:\d\d:\d\d", "by": "[^"]*", "kinds": \[') -and ($tw -match '## file=[^#]*\{"rule": "quotes", "found": 4, "fixed": 4, "left": 0, "hand": false\}') -and ($tw -match '## file=[^#]*"Other\.docx": \{"draft": "d0"') -and ($tw -notmatch '## file=[^#]*(board|crews|plan holds)')) $tw
            Check '1.59.0 (TW-2): a 3,000-paragraph volume is read in good time (the seconds are in the line above)' (($tw -match '## long=(\d+) s left=\d+') -and ([int]$Matches[1] -lt 180)) $tw
            # 1.72.0 (LD-3, item 300, with Stationkeeper 4.367.0): the same window beside PowerPoint, on a made-up Kestrel deck.
            [string]$teDeck = Join-Path $work 'Kestrel Brief 172.pptx'
            Remove-Item (Join-Path $work 'Kestrel Brief 172*') -Force -ErrorAction SilentlyContinue
            $dt = RunW $word 'SKW_Test.TW_DeckTe172' $teDeck
            Write-Output "DECKTE172: $dt"
            Check '1.72.0 (LD-3): the window opens on the deck with nothing ticked: slides, table, SmartArt and notes read, Format not checked yet, By Hand from Copy Review' (($dt -match '## first: kinds=\[Writing //\]\[Doubled words 3/0/3\]') -and ($dt -match '## first: [^#]*\[Quotation marks and apostrophes 2/0/2\]') -and ($dt -match '## first: [^#]*\[Speaker Notes //\][^#]*\[Doubled words 1/0/1\]') -and ($dt -match '## first: [^#]*\[Passive voice 1/0/1\]') -and ($dt -match '## first: [^#]*\| fix=False') -and ($dt -match '## brand: [^#]*title=Deck Technical Edit[^#]* saved=True') -and ($dt -notmatch 'ERROR')) $dt
            Check '1.72.0 (LD-3): Show goes to the slide and selects the words, a table''s slide too' (($dt -match '## show=Shown on slide 1\. sel=\[the ?') -and ($dt -match '## table=[^#]* slide=2') -and ($dt -match '## hand=[^#]* sel=\[was reviewed\]')) $dt
            Check '1.72.0 (LD-3): the first Fix saves one copy and works in it; the first deck is as it was' (($dt -match '## fix: Fixed 5 of 5: 3 words and 2 marks on 3 slides\. They are in Kestrel Brief 172 - edited \d{4}-\d\d-\d\d\.pptx') -and ($dt -match '## copies=1 first deck: saved=True kept=True')) $dt
            Check '1.72.0 (LD-3): only the wrong letters change: bold and italic stay where they were; the table and SmartArt are fixed, notes not ticked are not' ($dt -match '## copy=The crew said <ready> and the plan holds\. / It was reviewed by the board\. bold=\(crew\)\[plan\] cell=Mass of the bench art=Build the bench notes=Say the the plan twice\.') $dt
            Check '1.72.0 (LD-3): one comment on each slide with a word changed' ($dt -match '## comments=1/1/1 says=Technical edit: 1 word changed, 2 marks\. /') $dt
            Check '1.72.0 (LD-3): the next Fix goes into the same copy, and a slide keeps one comment' ($dt -match '## second: Fixed 1 of 1[^#]*## copies=1 notes=Say the plan twice\. comments=1 saved=True') $dt
            Check '1.72.0 (LD-3): Check Again reads the copy, and what was fixed still counts' (($dt -match '## again: kinds=\[Writing //\]\[Doubled words 3/3/0\]') -and ($dt -match '## again: [^#]*notes=Fixes go into Kestrel Brief 172 - edited')) $dt
            Check '1.72.0 (LD-3): the list of changes has every change, by slide' (($dt -match '## list=6 rows\|Slide\|Slide title\|Where\|Kind\|Was\|Now\|Words or format') -and ($dt -match '## row=1\|')) $dt
            Check '1.72.0 (LD-3): the report to the app is under the first deck''s name, with counts and no words of the deck' (($dt -match '## file=[^#]*"Kestrel Brief 172\.pptx": \{"draft": "k7"') -and ($dt -match '## file=[^#]*"app": "PowerPoint"') -and ($dt -match '## file=[^#]*\{"rule": "doubled", "found": 4, "fixed": 4, "left": 0, "notes": 1, "hand": false\}') -and ($dt -match '## file=[^#]*"Other\.docx"') -and ($dt -notmatch '## file=[^#]*(bench|board|plan holds|deck:)')) $dt
            # 1.77.0 (NC-2, item 313, with Stationkeeper 4.382.0): people's names, in the window and by a macro of their own.
            [void](TR1 $word 'T_SkPublish' "$effB|15|15|Effort Caption 5|nm")
            $nm = RunW $word 'SKW_Test.TW_Names177'
            Write-Output "NAMES177: $nm"
            Check '1.77.0 (NC-2): one row, nothing ticked; the text, a table, a footnote, a text box and the second header are read, and a text box in it (1.78.0, D121), each place saying why' (($nm -match '## first: kinds=\[People''s names 9/0/9\]') -and ($nm -match '## first: [^#]*\(Robert Tanner is on Resumes\)') -and ($nm -match '\[Robret Tanner\]') -and ($nm -match '\[Robert Taner\]') -and ($nm -match '\[Tannor\]') -and ($nm -match '\[Robert Tannr\]') -and ($nm -match '\[Robrt Tanner\]') -and ($nm -match '\[Robert Tanmer\]') -and ($nm -notmatch 'first: [^#]*= True') -and ($nm -notmatch 'ERROR at')) $nm
            Check '1.77.0 (NC-2): Show goes to the name' ($nm -match '## show=Robret Tanner ##') $nm
            Check '1.77.0 (NC-2): This is right keeps the name for this effort and writes it for the app' (($nm -match '## right=Bob Tanner is kept as right for this effort\.[^#]* now=8/0/8 file=\{"format": 1, "added": \[\{"name": "Bob Tanner", "document": "[^"]+", "at": "\d{4}-\d\d-\d\d \d\d:\d\d:\d\d"\}\]\}') -and ($nm -match '## again=8/0/8 bob=0')) $nm
            Check '1.77.0 (NC-2): Fix makes tracked changes with a comment (Word takes none in a header); Tick All leaves the name with two right spellings; one Undo puts them back' (($nm -match '## all: [^#]*->\s+Joan Smith[^#]* = False\]') -and ($nm -match '## fix: [^#]*status=Fixed 8 of 8: 8 tracked, 0 plain\.') -and ($nm -match '## revs=True track=False comments=[4-8] ## undone=True/True')) $nm
            Check '1.77.0 (NC-2): after Fix nothing is left: a word deleted as a tracked change is not read, with its comment there too' ($nm -match '## after=8/8/0 ##') $nm
            Check '1.77.0 (NC-2): the names read right everywhere, and the one to pick is as it was' (($nm -match '## text=Robert Tanner leads the crew\. / Our lead is Robert Tanner, and Bob Tanner signs\.') -and ($nm -match 'Jon Smith checks it\.') -and ($nm -match ' note=[^#]*Mr\. Tanner agreed\.') -and ($nm -match ' box=Lead: Robert Tanner') -and ($nm -match ' head=Kestrel, Robert Tanner\s*Robert Tanner, Kestrel') -and ($nm -match ' headbox=Signed: Robert Tanner')) $nm
            Check '1.77.0 (D119): an effort linked and no Global Standards workbook chosen says that, not that its workbook was not found' ($nm -match '## none=True over=An effort is linked \(Effort B\), but no Global Standards workbook is chosen, so its own standards were not looked for\.') $nm
            Check '1.77.0 (NC-2): a 3,000-paragraph volume is read in good time, and only the misspelled name is listed (the seconds are in the line above)' (($nm -match '## long=(\d+) s found=10/0/10') -and ([int]$Matches[1] -lt 120)) $nm
            [string]$nmDeck = Join-Path $work 'Kestrel Brief 177.pptx'
            Remove-Item (Join-Path $work 'Kestrel Brief 177*') -Force -ErrorAction SilentlyContinue
            $dn = RunW $word 'SKW_Test.TW_DeckNames177' $nmDeck
            Write-Output "DECKNAMES177: $dn"
            Check '1.77.0 (NC-2): the deck''s window has the row, and the speaker notes'' own' (($dn -match '^names=[^#]*\[Robret Tanner\]') -and ($dn -match '^names=[^#]*\[Bob Tanner\]') -and ($dn -match '## notes=[^#]*\[Robert Taner\]') -and ($dn -notmatch 'ERROR at')) $dn
            Check '1.77.0 (NC-2): in the deck, This is right leaves the name, Fix puts the other right in the copy, notes not ticked are not' (($dn -match '## right=Bob Tanner is kept as right for this effort\.') -and ($dn -match '## fix: Fixed 1 of 1') -and ($dn -match '## copy=Robert Tanner leads the crew\. / Bob Tanner signs\. notes=Thank Robert Taner\.')) $dn
            [void](TR1 $word 'T_SkLink' '')
            $rn = RunW $word 'SKW_Test.TW_RulesSetNone151'
            Check '1.51.0 (RF1): with no effort linked, a run names nothing' ($rn -eq 'note=[] say=Done.') $rn
            $tn = RunW $word 'SKW_Test.TW_WrongFormsNone146'
            Check '1.46.0 (M-TF): with no effort linked, Mark Wrong Forms says to link the effort''s folder and adds nothing' ($tn -match '^No effort is linked, so there are no right forms to check\. Link the effort''s folder [^#]* comments=0$') $tn
            # 1.67.0 (RF-2, item 270): Insert Cross-reference, and the ranges and appendix links Copy Review sends.
            $rg = @{}
            foreach ($part in 'tool', 'window', 'fix', 'half', 'appendix') {
                $rg[$part] = RunW $word 'SKW_Test.TW_Range167' $part
                Write-Output "RANGE167: $($rg[$part])"
            }
            Check '1.68.0 (XP-3): Insert starts with nothing ticked; one, with its title, with its page' (($rg.tool -match '## first: view=insert \| kind=Table picks=0 [^#]*insert=False') -and ($rg.tool -match '## ticked: [^#]*says=Table 1 \| [^#]*insert=True') -and ($rg.tool -match '## one=\[Read Table 1 first\.\]') -and ($rg.tool -match '## titled: [^#]*says=Table 2, Antenna sites \|') -and ($rg.tool -match '## title=\[Read Table 2, Antenna sites first\.\]') -and ($rg.tool -match '## paged: [^#]*says=Table 1 on page 1 ') -and ($rg.tool -match '## page=\[Read Table 1 on page 1 first\.\]')) $rg.tool
            Check '1.68.0 (XP-3): first through last shows the words first, another joining word for one range, writes it, one Undo takes it out' (($rg.tool -match '^tool: open= ## brand: [^#]*modeless') -and ($rg.tool -match '## will: [^#]*says=Tables 1 through 4 ') -and ($rg.tool -match '## to: [^#]*says=Tables 1 to 4 ') -and ($rg.tool -match '## now=\[Read Tables 1 through 4 first\.\] ## undone=\[Read  first\.\] fields=True') -and ($rg.tool -notmatch 'ERROR')) $rg.tool
            Check '1.68.0 (XP-3): the list shows a typed reference and changes nothing by looking' (($rg.window -match '^window: first: view=list \| All 2 \| To look at 2 ') -and ($rg.window -match '## same=True') -and ($rg.window -match '\[Tables 1 to 4; Typed; ') -and ($rg.window -notmatch 'ERROR')) $rg.window
            Check '1.68.0 (XP-3): Make It Live from the list, one Undo' (($rg.window -match '## range=\[The hours are in Tables 1 through 4 for the Kestrel crew\.\]') -and ($rg.window -match '## undone=True')) $rg.window
            Check '1.68.0 (XP-3): Point It Elsewhere' (($rg.window -match '## row: [^#]*do=Point It Elsewhere\.\.\.') -and ($rg.window -match '## picking: view=point ') -and ($rg.window -match '## one=\[Read Table 3 first\.\]')) $rg.window
            Check '1.68.0 (XP-3): a table added first leaves old numbers; Fix the Sure Ones puts them right' (($rg.window -match '## old: [^#]*Old number') -and ($rg.window -match '## fixed: [^#]*fix=False') -and ($rg.window -match '## after=\[The hours are in Tables 2 through 5 for the Kestrel crew\.\]\[Read Table 4 first\.\]\[See Appendix A for more\.\]') -and ($rg.window -match '## fixed: [^#]*To look at 1 ')) $rg.window
            Check '1.68.0 (XP-3): Appendix A, typed in its heading, is listed and made live' (($rg.window -match '\[Appendix A; Typed; Appendix A Resumes\]') -and ($rg.window -match '## app: [^#]*To look at 0 [^#]*It is live now, and follows Appendix A Resumes\.')) $rg.window
            Check '1.67.0 (RF-2): a list, and every number follows when a table is added before them' (($rg.tool -match '## list=\[Read Tables 1, 2, and 4 first\.\]') -and ($rg.tool -match '## after a new first table=\[Read Tables 2, 3, and 5 first\.\]')) $rg.tool
            Check '1.67.0 (RF-2): a typed range from Copy Review is made live, tracked, once' ($rg.fix -eq 'fix: waits=True ## why=[] ## done=True ## now=[The hours are in Tables 1 through 4 for the Kestrel crew.] fields=2') $rg.fix
            Check '1.67.0 (RF-2): a range with one end linked already' ($rg.half -eq 'half: took=1 waits=True ## why=[] ## done=True ## now=[The hours are in Tables 1 through 4 for the Kestrel crew.] fields=2') $rg.half
            Check '1.67.0 (RF-2): Appendix A links to a heading that has it typed' ($rg.appendix -eq 'appendix: why=[] ## now=[See Appendix A for more.] fields=1') $rg.appendix
            # 1.67.0 (RF-4, item 270): Insert Field Code, from the list the app hands over.
            $fn = @{}
            foreach ($part in 'window', 'fields', 'header', 'refuse') {
                $fn[$part] = RunW $word 'SKW_Test.TW_Field167' $part
                Write-Output "FIELD167: $($fn[$part])"
            }
            Check '1.67.0 (RF-4): Insert Field Code shows an example and the code, puts it in, one Undo takes it out' (($fn.window -match '^window: open= ## brand: [^#]*modeless') -and ($fn.window -match '## first: need=Page 3 of 12 [^#]*example=Page 3 of 12 \| code=Page \{ PAGE \} of \{ NUMPAGES \} \| insert=True') -and ($fn.window -match '## now=\[Read Page 1 of 1 first\.\] ## undone=\[Read  first\.\]') -and ($fn.window -notmatch 'ERROR')) $fn.window
            Check '1.67.0 (RF-4): a count from 5 (a field inside a field), a caption by chapter' (($fn.fields -match '## count=\[Read Requirement 5 first\.\] next=\[Read Requirement 6Requirement 5 first\.\]|## count=\[Read Requirement 5 first\.\] next=\[Read Requirement 5Requirement 6 first\.\]') -and ($fn.fields -match '## chapter=\[Read Exhibit 1-1 first\.\]') -and ($fn.fields -notmatch 'ERROR')) $fn.fields
            Check '1.67.0 (RF-4): the heading this page is in, put in a header' (($fn.header -match '## header=\[Approach\] fields=1') -and ($fn.header -notmatch 'ERROR')) $fn.header
            Check '1.67.0 (RF-4): what the document lacks is said, and nothing is left behind' (($fn.refuse -match 'no style named Glossary Term') -and ($fn.refuse -match 'no Subject yet') -and ($fn.refuse -match '## same=True') -and ($fn.refuse -notmatch 'ERROR')) $fn.refuse
            # 1.67.0 (RF-3, item 270): the memory of what references point to, and its repair in Update Field Codes.
            $mr = RunW $word 'SKW_Test.TW_Parts166' 'memory'
            Write-Output "MEMORY167: $mr"
            Check '1.67.0 (RF-3): Update Field Codes remembers what a reference points to, inside the document' (($mr -match '## ref=\[Last words\. See Table 1-1\] ## vars=1 ') -and ($mr -cnotmatch 'ERROR')) $mr
            Check '1.67.0 (RF-3): a bookmark stretched over a new line is pulled back' ($mr -match '## pulled=\[Last words\. See Table 1-1\]') $mr
            Check '1.67.0 (RF-3): a caption moved and typed again: its reference is right, listed, under the same name, one Undo' (($mr -match '## did: [^#]*1 cross-reference put right, to Table 2-1 Crew hours by site and week\.') -and ($mr -match '## now=\[Last words\. See Table 2-1\] same=True') -and ($mr -match '## undone=True')) $mr
            Check '1.67.0 (RF-3): changed words are not guessed; the closest is named' (($mr -match '## guess=\[Last words\. See Error![^\]]*\]') -and ($mr -match '## said=[^#]*Closest: Table 2-1 Crew hours by site')) $mr
            # 1.69.0 (HT-4, item 274): a section's hidden tag that was lost goes back.
            $st = RunW $word 'SKW_Test.TW_Parts166' 'sections'
            Write-Output "SECTIONS169: $st"
            Check '1.69.0 (HT-4): headings that match the outline get their tags, said once; another effort''s tag stays' (($st -match '## first: [^#]*2 headings tagged as sections of our outline\.') -and ($st -match '## first: [^#]*\[_SKH00000001=Approach/\]\[_SKH0000FFFF=Some words here\.\]\[_SKH00000002=Staff/\]|## first: [^#]*\[_SKH00000001=Approach/\]\[_SKH00000002=Staff/\]\[_SKH0000FFFF=Some words here\.\]') -and ($st -cnotmatch 'ERROR')) $st
            Check '1.69.0 (HT-4): a heading deleted and typed again loses its tag; Update Field Codes puts it back, listed, one Undo' (($st -match '## lost: (?![^#]*_SKH00000002)') -and ($st -match '## back: [^#]*1 section tag put back[^#]*listed: [^#]*Section tag, put back[^#]*\[_SKH00000002=Staff/\]') -and ($st -match '## undone: (?![^#]*_SKH00000002)[^#]*_SKH00000001')) $st
            Check '1.69.0 (HT-4): a reworded heading keeps its tag and its new words are remembered; a lost one with other words is listed, not guessed' (($st -match '## reworded: [^#]*\[_SKH00000001=Apxyzproach/\]') -and ($st -match '## guess: (?![^#]*_SKH00000002)[^#]*hidden tag is gone, and no heading has these words now') -and ($st -match '## vars=1/H00000001=Apxyzproach/H00000002=Staff ##')) $st
            Check '1.69.0 (HT-4): a new heading typed in front of a tagged one does not take its tag' ($st -match '## front: [^#]*\[_SKH00000001=Apxyzproach/\]') $st
            Check '1.69.1 (HT-4): over two headings and neither has its words: listed with both, not guessed, and the tag stays as it is' (($st -match '## unsure: [^#]*covers more than one heading[^#]*New Heading[^#]*Retiring Surprises[^#]*\[_SKH00000001=New Heading/Retiring Surprises/\]') -and ($st -match '## kept=1/H00000001=Apxyzproach/')) $st
            # 1.68.0 (XP-4 and call l, item 272): a section number put in the footer by hand; the list as a window with Choose Now.
            $ft = RunW $word 'SKW_Test.TW_Parts166' 'footer'
            Write-Output "FOOTER168: $ft"
            Check '1.68.0 (XP-4): a section number put in the footer by hand comes out, and is listed' (($ft -match '## foot1=Kestrel [\d-]+ fields=1 by=(True|-1)') -and ($ft -match '## foot2=Kestrel [\d-]+ fields=1 by=(True|-1)') -and ($ft -match '## said=[^#]*in the footer by hand') -and ($ft -notmatch 'ERROR')) $ft
            Check '1.68.0 (XP-4): the table of contents reads as the pages do, by section' (($ft -match '## before=[^#]*toc=\[[^\]]*Approach:1/[^\]]*Staff:2/?\]') -and ($ft -match '## toc=\[[^\]]*Approach:1-1/[^\]]*Staff:2-1/?\]') -and ($ft -match '## again: [^#]*0 sections')) $ft
            $cn = RunW $word 'SKW_Test.TW_Parts166' 'choose'
            Write-Output "CHOOSE168: $cn"
            Check '1.68.0: Update Field Codes lists what was left first, and Choose Now opens the Cross-references window on it' (($cn -match '## brand: [^#]*modeless') -and ($cn -match '## list: rows=\d+ choose=True [^#]*\[Left; Cross-reference;') -and ($cn -match '## why=\[\] ## opened: view=list [^#]*row=0 \| \[Error[^;]*; Broken') -and ($cn -match '## now=\[See Table 1-1') -and ($cn -cnotmatch 'ERROR')) $cn
            # 1.60.0 to 1.65.0 (WM-1 to WM-6, item 266): the ten tools from his own macro list, with no effort linked.
            $wm = @{}
            foreach ($part in 'fonts', 'page', 'find', 'clean', 'export', 'part', 'list', 'ref', 'reports') {
                $wm[$part] = RunW $word 'SKW_Test.TW_Wm165' $part
                Write-Output "WM165: $($wm[$part])"
            }
            Check '1.65.0 (WM-1): Change Fonts and Spacing says how many, changes that many, one Undo' (($wm.fonts -match '## did: [^#]*Changed (\d+) of \1 ') -and ($wm.fonts -match '## now=Courier New/Courier New ## undone=True') -and ($wm.fonts -match '## brand: [^#]*modeless') -and ($wm.fonts -notmatch 'ERROR')) $wm.fonts
            Check '1.65.0 (WM-1): a style in a symbol font (Wingdings) keeps it and takes the size' ($wm.fonts -match '## marks: [^#]*ticked=1 [^#]*## symbol=Wingdings 14$') $wm.fonts
            Check '1.65.0 (WM-2): Page Setup changes the ticked margin, one Undo' (($wm.page -match '## did: [^#]*Changed 1 of 1 section') -and ($wm.page -match '## now=57\.6 ## undone=True') -and ($wm.page -notmatch 'ERROR')) $wm.page
            Check '1.65.0 (WM-2): Landscape Here turns the paragraph''s own section only, one Undo' (($wm.page -match '## turned=010 ## back=1$')) $wm.page
            Check '1.65.0 (WM-3): Find and Highlight marks what it listed, one Undo' (($wm.find -match '## found: [^#]*2 places') -and ($wm.find -match '## lit=\[Kestrel\]\[kestrel\] ##') -and ($wm.find -match '## undone= ## select: [^#]*Selected 2 places') -and ($wm.find -match '## text same=True$') -and ($wm.find -notmatch 'ERROR')) $wm.find
            Check '1.65.0 (WM-4): Clean Up takes out the empty paragraph and the extra space only, one Undo' (($wm.clean -match '## now=Approach/The Kestrel crew keeps its plan\./One/Two/Staff/Three/Last words about kestrel\./ ## undone=True') -and ($wm.clean -notmatch 'ERROR')) $wm.clean
            Check '1.65.0 (WM-5): Export writes a row a comment to a Word table' (($wm.export -match '## did: [^#]*2 rows written') -and ($wm.export -match '## docs=1 ## table=3 rows, ') -and ($wm.export -notmatch 'ERROR')) $wm.export
            Check '1.65.0 (WM-5): Save Part makes a document a Heading 1 section; the open one is as it was' (($wm.part -match '\[01 Approach\.docx: Approach/The Kestrel[^\]]*Heading 1\]\[02 Staff\.docx: Staff/Three/Last words[^\]]*Heading 1\] ## same=True') -and ($wm.part -notmatch 'ERROR')) $wm.part
            Check '1.65.0 (WM-6): Restart List Numbering after every heading, one Undo; a number in a line' (($wm.list -match '## was=123 ') -and ($wm.list -match '## will: [^#]*Will start 1 list again') -and ($wm.list -match '## now=121 ## undone=123 ##') -and ($wm.list -match '## fields=1$')) $wm.list
            Check '1.65.0 (WM-6): Cross-reference: Number Only keeps the reference and follows the caption' (($wm.ref -match '^ref: was=Figure 1 ## will: 1 cross-reference ') -and ($wm.ref -match '## now=1 ## undone=True ## updated=1 fields=True$')) $wm.ref
            Check '1.65.0: Content Past the Margins, Widows and Orphans, and the cell limit report' (($wm.reports -match '^reports: margins: [^#]*past the right') -and ($wm.reports -match '## widows: 0 widow\(s\) and 0 orphan\(s\)') -and ($wm.reports -match '## cells: [^#]*holds 33 characters; the most is 10') -and ($wm.reports -notmatch 'ERROR')) $wm.reports
            # 1.66.0 (QP-4 to QP-6, item 269): Quick Parts, Fix This Table and Update Field Codes on a template of the test's own.
            $qp = @{}
            foreach ($part in 'insert', 'save', 'old', 'table', 'numbers') {
                $qp[$part] = RunW $word 'SKW_Test.TW_Parts166' $part
                Write-Output "QP166: $($qp[$part])"
            }
            Check '1.66.0 (QP-6): Quick Parts finds one, puts it in with its mark, one Undo' (($qp.insert -match '## list: [^#]*1 of 2') -and ($qp.insert -match '## did: [^#]*status=Put in: Kestrel Callout') -and ($qp.insert -match '## now=[^#]*New callout[^#]* ## mark=_SKP_55555555_66666666 ## undone=True') -and ($qp.insert -match '## brand: [^#]*modeless') -and ($qp.insert -notmatch 'ERROR')) $qp.insert
            Check '1.66.0 (QP-6): the selection is saved whole, for the effort only' (($qp.save -match '## did: [^#]*status=Saved: Key words, for this effort only') -and ($qp.save -match '## file=Some words here\./Second words here\./') -and ($qp.save -match '## json=[^#]*"name": "Key words", "category": "Callouts", "kind": "Text", "replaces": ""') -and ($qp.save -notmatch 'ERROR')) $qp.save
            Check '1.66.0 (QP-6): the ones out of date are listed and updated, in the text and the header, one Undo' (($qp.old -match '## list: [^#]*Out of date in this document: 2') -and ($qp.old -match '## did: [^#]*2 Quick Parts updated') -and ($qp.old -match '## now=[^#]*New callout[^#]* ## header=New header/? ## left=0 ## undone=True') -and ($qp.old -notmatch 'ERROR')) $qp.old
            Check '1.66.0 (QP-6): a document on another template is left alone and says why' ($qp.old -match '## other: [^#]*Nothing was changed\. ## same=True') $qp.old
            Check '1.66.0 (QP-4): the picture of the design is under the words above it, over the boxes below it, inside the window, with its fills showing' ($qp.table -match '## picture: cells=5 under=True over=True inside=True solid=True readable=True filled=3 ##') $qp.table
            Check '1.66.0 (QP-4): Fix This Table gives the look, keeps words and merged cells, takes its column widths and alignment, numbers the caption, one Undo' (($qp.table -match '## did: [^#]*Done: this table is') -and ($qp.table -match '## styles=Caption,Table Header,Table Header,Table Text,Table Text,Table Text ## share=60 align=1 ## font=True bold=-1 ## words=True ## fields=2 ## mark=1 ## undone=True') -and ($qp.table -notmatch 'ERROR')) $qp.table
            Check '1.66.0 (QP-5): Update Field Codes makes typed captions real and follows a moved heading, one Undo' (($qp.numbers -match '## caps=\[Table 1-1\.[^\]]*\]\[Table 2-1\.[^\]]*\] ##') -and ($qp.numbers -match '## moved=\[Table 2-1\.[^\]]*\]\[Table 3-1\.[^\]]*\] ##') -and ($qp.numbers -match '## undone=True') -and ($qp.numbers -notmatch 'ERROR')) $qp.numbers
            $c = RunW $word 'SKW_Test.TW_Cache'
            $r = RunW $word 'SKW_Test.TW_Rules'
            Check 'Unlink removes the local copy; the tools go back to the workbook' (($c -eq 'no cache') -and ($r -match '^note=Standards: Team standards\.xlsx \|') -and ($r -match 'caption=Caption \|')) "$c ;; $r"
        }
        finally { [void](TR1 $word 'T_SkLink' '') }
        $doc.Close([ref]0)
    }

    # 17. 1.1.0: SharePoint and OneDrive: keep on this device, conflict copies, the link offered from the document's folder.
    [string]$effC = Join-Path $work 'Effort C'
    [string]$effA = Join-Path $work 'Effort A'
    Remove-Item $effC -Recurse -Force -ErrorAction SilentlyContinue
    Invoke-WordJob -Root $Root -Job {
        param($word)
        $d = OpenDoc $word $sample
        try {
            [void](TR1 $word 'T_SkPublish' "$effC|2|2|C Caption")
            [void](New-Item (Join-Path $effC 'Volume I') -ItemType Directory -Force)
            [void](TR1 $word 'T_SkMakeData' "$effA|current")
            [void](TR1 $word 'T_SkLink' '')
            $sg = TR1 $word 'T_SkSuggest' "$effC\Volume I|0"
            Check 'not linked, document inside an effort folder: offers to link it' ($sg -eq 'suggest=This document is in the effort''s folder for Effort B. Link it? [Use This Folder]') $sg
            [void](TR1 $word 'T_SkLink' $effA)
            $sg = TR1 $word 'T_SkSuggest' "$effC\Volume I|0"
            Check 'linked to another effort: offers to switch' ($sg -eq 'suggest=This document is in Effort B, but the menu reads Effort A. Switch? [Use This Folder]') $sg
            $sg = TR1 $word 'T_SkSuggest' "$effC\Volume I|1"
            $lf = TR $word 'T_SkLinkFiles'
            Check 'Use this folder links the document''s effort, and the offer goes away' (($sg -match 'after: The effort''s folder: Current  \|  [^|]*\\Effort C /') -and ($sg -match 'suggest now=none') -and ($lf -like 'Current*')) "$sg ;; $lf"
            $sg = TR1 $word 'T_SkSuggest' "$work|0"
            $sg2 = TR1 $word 'T_SkSuggest' "https://example.sharepoint.com/sites/p/Shared Documents|0"
            Check 'no offer for a document outside any effort folder or opened from the web' (($sg -eq 'suggest=none') -and ($sg2 -eq 'suggest=none')) "$sg ;; $sg2"

            $w = TR1 $word 'T_SkWarn' ''
            Check 'a plain local folder: no sync warning' ($w -eq 'Current | warn=') $w
            $w = TR1 $word 'T_SkWarn' 'effort c=100000'
            Check 'synced, not kept on this device: says how to fix it' ($w -match 'warn=The effort''s folder is synced but not kept on this device\. Right-click it > Always keep on this device') $w
            $w = TR1 $word 'T_SkWarn' 'effort c=80000'
            Check 'kept on this device: no warning' ($w -eq 'Current | warn=') $w
            $w = TR1 $word 'T_SkWarn' 'effort c=80000;rules.json=400000'
            Check 'an online-only file is named' ($w -match 'warn=1 file\(s\) are online-only \(rules\.json\)\. Offline they cannot open') $w
            [IO.File]::WriteAllText((Join-Path $effC 'Stationkeeper Data\rules\rules-OTHERPC.json'), '{}')
            $w = TR1 $word 'T_SkWarn' ''
            Remove-Item (Join-Path $effC 'Stationkeeper Data\rules\rules-OTHERPC.json') -Force
            Check 'a OneDrive conflict copy is named; the real files still used' (($w -like 'Current | warn=OneDrive kept conflicting copies (rules-OTHERPC.json)*')) $w
            $cn = TR $word 'T_SkConflictNames'
            Check 'conflict-copy names: name-PC and name (1), not the real files or .tmp' ($cn -eq 'rules-DESKTOP1.json=True;manifest (1).json=True;effort-PC.dic=True;effort-LAPTOP 7.dotx=True;rules.json=False;rules.json.tmp=False;effort.dotx=False;notes-x.json=False;manifest.json=False;effort-data.schema.json=False;effort-data-PC2.json=True;') $cn
        }
        finally { [void](TR1 $word 'T_SkLink' '') }
        $d.Close([ref]0)
    }

    # 18. 1.3.0: the kit's menu lists its installers; Add from a template; the admin's Show and Category filters; the menu's Category.
    [string]$kitCopy = Join-Path $work 'Kit copy.dotm'
    [string]$srcT = Join-Path $work 'Source.dotm'
    Copy-Item $kit $kitCopy -Force
    Remove-Item $srcT -Force -ErrorAction SilentlyContinue
    Invoke-WordJob -Root $Root -Job {
        param($word)
        $k = OpenDoc $word $kitCopy
        [void]$k.VBProject.VBComponents.Import([string](Join-Path $Root 'test\SK_Test.bas'))
        $ke = TR $word 'T_KitEntries'
        Check 'the kit''s menu lists its installers and Add Macros From Template, described' (($ke -match 'installer=True') -and ($ke -match 'SK_Install\.StationkeeperMacrosInstall\[Install the Menu and Admin in a Template/Install and add/1/True\]') -and ($ke -match 'SK_Install\.StationkeeperToolsRemove\[Remove Stationkeeper Tools from a Template/Install and add/1/True\]') -and ($ke -match 'SK_Macros\.AddMacrosFromTemplate\[Add Macros From Template/Install and add/1/True\]')) $ke
        $mc = TR1 $word 'T_MenuCat' 'Stationkeeper|Install and add'
        Check 'kit menu: Stationkeeper + Install and add shows the seven (1.6.0 adds the ribbon tab pair)' (($mc -match '-> 7:') -and ($mc -match '\[Install Stationkeeper Tools in a Template\]')) $mc
        $k.Close([ref]0)
        # A source template: a module of its own with a catalog entry, and one named like the sample's Module1.
        $s = $word.Documents.Add()
        $m = $s.VBProject.VBComponents.Add(1); $m.Name = 'Extras'
        $m.CodeModule.AddFromString("Option Explicit`r`n' Says alpha.`r`nPublic Sub MacroAlpha()`r`n    Debug.Print ""alpha""`r`nEnd Sub`r`n`r`nPublic Sub MacroBeta()`r`n    Debug.Print ""beta""`r`nEnd Sub`r`n")
        $m2 = $s.VBProject.VBComponents.Add(1); $m2.Name = 'Module1'
        $m2.CodeModule.AddFromString("Public Sub FromSource()`r`nEnd Sub`r`n")
        [void]$s.CustomXMLParts.Add('<macros xmlns="urn:stationkeeper:macros:1" menuTitle="Source"><categories><category order="1">Imported</category></categories><macro run="Extras.MacroAlpha" shown="1"><title>Alpha From Source</title><category>Imported</category><description>From the source catalog.</description><stationkeeper>Not related</stationkeeper></macro></macros>')
        $fmt = 15; $p = $srcT; $s.SaveAs2([ref]$p, [ref]$fmt)
        $s.Close([ref]0)
        Check 'source template made' (Test-Path $srcT) $srcT
    }
    Invoke-WordJob -Root $Root -Job {
        param($word)
        $d = OpenDoc $word $sample
        $ke = TR $word 'T_KitEntries'
        Check 'other templates: no installer entries in the menu' ($ke -eq 'installer=False |') $ke
        $h = TR1 $word 'T_HideForTest' 'RepeatHeaderRows'
        $af = TR $word 'T_AdminFilters'
        Write-Output "FILTERS: $($af.Substring(0, [Math]::Min(1500, $af.Length)))"
        Check 'admin Show has the five choices; Category lists the categories' (($af -match 'choices: All visible\|Stationkeeper\|Hidden\|Description missing\|Other\| cats:All categories\|') -and ($af -match 'cats:All categories\|[^|]*\|?.*\|Field Codes\|')) $af.Substring(0, 300)
        Check 'Hidden lists the hidden macro; All visible leaves it out' (($af -match 'HIDDEN \d+:[^|]*\[Repeat Header Rows\]') -and ($af -notmatch 'ALL \d+:[^|]*\[Repeat Header Rows\]')) $h
        Check 'Stationkeeper lists the tools, not own macros; Other the reverse' (($af -match 'SK \d+:[^|]*\[Style Inspector\]') -and ($af -notmatch 'SK \d+:[^|]*\[Fit Tables To Margins\]') -and ($af -match 'OTHER \d+:[^|]*\[Fit Tables To Margins\]') -and ($af -notmatch 'OTHER \d+:[^|]*\[Style Inspector\]')) ''
        Check 'Stationkeeper + category Field Codes: just the field tools' (($af -match 'SKFIELDS \d+:[^|]*\[Field Code Report\]') -and ($af -notmatch 'SKFIELDS \d+:[^|]*\[Style Inspector\]')) ''
        $mc = TR1 $word 'T_MenuCat' 'All macros|Field Codes'
        Check 'menu Category: the categories, then only that category''s macros' (($mc -like 'All categories|*') -and ($mc -match '\[Field Code Report\]') -and ($mc -notmatch '\[Style Inspector\]')) $mc
        $ad = TR1 $word 'T_AddFrom' "$srcT|Extras;Module1|0"
        Write-Output "ADDFROM: $ad"
        Check 'Add from a template lists its modules, kind, macros and what is already here' (($ad -match 'Source\.dotm: 2 module\(s\), read from its code\.') -and ($ad -match '\[Extras/Module/2/No\]') -and ($ad -match '\[Module1/Module/1/Yes\]')) $ad
        Check 'ticked modules: new one copied in, same-named one left alone, backup made' (($ad -match 'Copied in from Source\.dotm: Extras\.') -and ($ad -match 'Module1: already here') -and ($ad -match 'Backup: ')) ''
        Check 'its macros join the catalog, described from its catalog, waiting for Save' (($ad -match 'IMPORTED 1: \[Alpha From Source\]') -and ($ad -match 'scan: Extras\.MacroAlpha Extras\.MacroBeta') -and ($ad -match 'pending [1-9]')) ''
        $d.Close([ref]0)
    }


    # 19. 1.4.0: PowerPoint fixers on a deck with a pasted-in master, a copy layout, a font not allowed, a covered logo and a typed number; the media list.
    [string]$deck2 = Join-Path $work 'Deck 1.4.pptx'
    [string]$tpl2 = Join-Path $work 'Team Template 1.4.potx'
    [string]$fx = Join-Path $work 'Deck 1.4 fixes'
    Remove-Item $deck2, $tpl2 -Force -ErrorAction SilentlyContinue
    Remove-Item $fx -Recurse -Force -ErrorAction SilentlyContinue
    Get-ChildItem $work -Filter 'Deck 1.4 - fixed *.pptx' -ErrorAction SilentlyContinue | Remove-Item -Force -ErrorAction SilentlyContinue
    [void](New-Item $fx -ItemType Directory -Force)
    function Short([string]$t, [int]$n = 400) { $t.Substring(0, [Math]::Min($n, $t.Length)) }
    Invoke-WordJob -Root $Root -Job {
        param($word)
        $doc = NewFrom $word $sample
        try {
            $m = RunW $word 'SKW_Test.TW_MakeDeck2' "$deck2|$tpl2"
            Check 'deck 1.4 made: five slides, a second master' ((Test-Path $deck2) -and (Test-Path $tpl2) -and ($m -match 'slides=5 designs=2') -and ($m -match 'media5=Linked picture')) $m
            $r = RunW $word 'SKW_Test.TW_Deck' 'SKP_DeckTemplateCheck'
            Check 'template check: the pasted-in master and the copy layout, against the team template' (($r -like '2 master(s), 1 foreign; 1 copy layout(s)*') -and ($r -match 'Team Template 1\.4\.potx') -and ($r -match 'Copy of ')) (Short $r)
            $p = Join-Path $fx 'conform.pptx'
            $r = RunW $word 'SKW_Test.TW_Fix' "SKP_DeckConformToTemplate|$p"
            $i = RunW $word 'SKW_Test.TW_Inspect' $p
            Check 'conform: both odd slides moved onto template layouts; the foreign master and the copy layout gone' (($r -like '2 slide(s) moved, 0 left.*') -and ($r -match '1 unused master\(s\) deleted') -and ($i -match '^designs=1 ') -and ($i -notmatch '\[1_')) "$(Short $r 200) ## $(Short $i 300)"
            $p = Join-Path $fx 'unused.pptx'
            $r = RunW $word 'SKW_Test.TW_Fix' "SKP_DeckRemoveUnusedLayouts|$p"
            $i = RunW $word 'SKW_Test.TW_Inspect' $p
            Check 'remove unused layouts: the foreign master''s spare layouts go; used ones and both masters stay' (($r -match '^[1-9]\d* unused layout\(s\) and 0 unused master') -and ($i -match '^designs=2 ') -and ($i -match '\[1_')) "$(Short $r 200) ## $(Short $i 300)"
            $r = RunW $word 'SKW_Test.TW_Fix' 'SKP_DeckRemoveUnusedLayouts|'
            $nm = RunW $word 'SKW_Test.TW_Names'
            Check 'a fix with no target saves "<deck> - fixed <date>.pptx" beside the deck; names lose only their extension' (($r -match 'Fixed copy: .*\\Deck 1\.4 - fixed \d{4}-\d\d-\d\d \d{4}\.pptx') -and ($nm -eq 'Deck 1.4|.xlsx|C:\a.b\Deck|.hidden|')) "$(Short $r 200) ## $nm"
            $r = RunW $word 'SKW_Test.TW_Deck' 'SKP_DeckFontAudit'
            Check 'font audit: Comic Sans MS not allowed' ($r -match 'Not allowed \| Comic Sans MS') (Short $r)
            $p = Join-Path $fx 'fonts.pptx'
            $r = RunW $word 'SKW_Test.TW_Fix' "SKP_DeckFontFix|$p"
            $i = RunW $word 'SKW_Test.TW_Inspect' $p
            Check 'font fix: the copy''s text is back on the theme font' (($r -match '^[1-9]\d* text run\(s\) set back') -and ($i -match 'fonts2=') -and ($i -notmatch 'fonts2=[^|]*Comic Sans')) "$(Short $r 200) ## $(Short $i 300)"
            $r = RunW $word 'SKW_Test.TW_Fix' 'SKP_DeckOverlapCheck|-'
            Check 'overlap check: the wide band covers the master logo and the slide number place' (($r -match 'Wide band \| Team Logo \(master graphic\)') -and ($r -match 'Wide band \| Slide number \(layout\) \| High') -and ($r -match '^[1-9]\d* overlap\(s\), [1-9]\d* high\.') -and ($r -notmatch 'Marked copy')) (Short $r 600)
            $p = Join-Path $fx 'overlaps.pptx'
            $r = RunW $word 'SKW_Test.TW_Fix' "SKP_DeckOverlapCheck|$p"
            $i = RunW $word 'SKW_Test.TW_Inspect' $p
            Check 'overlap check: a marked copy outlines each one' (($r -match 'Marked copy: ') -and ($i -match 'marks=[1-9]')) "$(Short $r 200) ## $(Short $i 300)"
            $r = RunW $word 'SKW_Test.TW_Deck' 'SKP_DeckSlideNumberCheck'
            Check 'slide number check: four slides without, the typed 2 found' (($r -like '4 slide(s) without a number, 0 layout(s) without the placeholder, 1 typed*') -and ($r -match 'Number typed as text')) (Short $r)
            $p = Join-Path $fx 'numbers.pptx'
            $r = RunW $word 'SKW_Test.TW_Fix' "SKP_DeckSlideNumberFix|$p"
            $i = RunW $word 'SKW_Test.TW_Inspect' $p
            Check 'slide number fix: numbers on slides 2-5, none on the title slide, the typed one gone' (($r -match '4 on, 0 off, 1 typed removed') -and ($i -match ' 1:[^:]*:num=0') -and ($i -match ' 2:[^:]*:num=1') -and ($i -match ' 3:[^:]*:num=1') -and ($i -match ' 4:[^:]*:num=1') -and ($i -match ' 5:[^:]*:num=1') -and ($i -match 'typed2=0')) "$(Short $r 200) ## $(Short $i 400)"
            $p = Join-Path $fx 'banned.pptx'
            $r = RunW $word 'SKW_Test.TW_Fix' "SKP_DeckBannedPhrasesFix|$p"
            $i = RunW $word 'SKW_Test.TW_Inspect' $p
            Check 'banned phrases fix: utilize becomes use, capitals kept, a comment says so' (($r -match '^[1-9]\d* replaced') -and ($i -match 'text2=We use proven tools\. Use them well\.') -and ($i -match 'comment2=[^|]*Replaced "utilize" with "use"')) "$(Short $r 200) ## $(Short $i 500)"
            $i = RunW $word 'SKW_Test.TW_InspectOpen'
            Check 'the open deck is never changed by the fixers' (($i -match '^designs=2 ') -and ($i -match 'typed2=1') -and ($i -match 'Comic Sans') -and ($i -match 'marks=0')) (Short $i 400)
            $md = RunW $word 'SKW_Test.TW_Media'
            Write-Output "MEDIA: $md"
            Check 'media list: the two pictures and the linked one, by slide; two without alt text' (($md -match '^list: 3: \[2/[^/]+/Picture/Rocket on the pad\] \[2/[^/]+/Picture/\(none\)\] \[5/[^/]+/Linked picture/\(none\)\]') -and ($md -match 'noalt: 2:')) (Short $md 500)
            Check 'media list: names from alt text, a rename, and no duplicate names on a slide' (($md -match 'nameall: 1 renamed') -and ($md -match 'rename: [^|]*\| now Second photo') -and ($md -match 'dup: Slide 2 already has a shape named Second photo') -and ($md -match '\[S2 Picture - Rocket on the pad\]') -and ($md -match '\[Second photo\]')) ''
        }
        finally { [void](RunW $word 'SKW_Test.TW_CloseDeck') }
        $doc.Close([ref]0)
    }


    # 20. 1.5.0: PowerPoint batch 3 on a deck with an acronym, a drifted title, French text, an off-theme color, an overflow, a wrong footer, pictures, links and tables.
    [string]$deck3 = Join-Path $work 'Deck 1.5.pptx'
    [string]$fx3 = Join-Path $work 'Deck 1.5 fixes'
    Remove-Item $deck3 -Force -ErrorAction SilentlyContinue
    Remove-Item $fx3 -Recurse -Force -ErrorAction SilentlyContinue
    [void](New-Item $fx3 -ItemType Directory -Force)
    Invoke-WordJob -Root $Root -Job {
        param($word)
        $doc = NewFrom $word $sample
        try {
            $m = RunW $word 'SKW_Test.TW_MakeDeck3' $deck3
            Check '1.5.0: deck 1.5 made' ((Test-Path $deck3) -and ($m -like 'slides=4 *') -and ($m -notmatch 'bmp=0')) $m
            $set = @(); foreach ($kv in @('DeckFooterText|CUI // Proprietary', 'DeckMarking|CUI', 'DeckTableStyle|{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}', 'DeckLanguage|en-US')) { $set += RunW $word 'SKW_Test.TW_SetSetting' $kv }
            Check '1.5.0: the deck settings read back' (($set -join '|') -eq 'CUI // Proprietary|CUI|{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}|en-US') ($set -join '|')
            $p = Join-Path $fx3 'acronyms.pptx'
            $r = RunW $word 'SKW_Test.TW_Fix' "SKP_DeckAcronymFirstUseFix|$p"
            $i = RunW $word 'SKW_Test.TW_Inspect3' $p
            Check 'acronym first use: RFP spelled out in the body of slide 2, the title left short, a comment says so' (($r -match '^[1-9]\d* spelled out at first use') -and ($r -match '\| 2 \| RFP \| Request for Proposal \(RFP\) \|') -and ($i -match 'body2=We answer the Request for Proposal \(RFP\) in full\.') -and ($i -match 'com2=[1-9]')) "$(Short $r 300) ## $(Short $i 300)"
            $r = RunW $word 'SKW_Test.TW_Deck' 'SKP_DeckMarkingCheck'
            Check 'marking check: three slides without a footer, one with Draft, three without CUI' ($r -like '3 slide(s) without a footer, 1 with a different footer, 3 without the marking.*') (Short $r)
            $p = Join-Path $fx3 'marking.pptx'
            $r = RunW $word 'SKW_Test.TW_Fix' "SKP_DeckMarkingFix|$p"
            $i = RunW $word 'SKW_Test.TW_Inspect3' $p
            Check 'marking fix: the team footer on all four slides, so CUI shows everywhere' (($r -like '0 placeholder(s) back, 3 on, 4 set, 0 still unmarked.*') -and ($i -match 'footers=\[CUI // Proprietary\]\[CUI // Proprietary\]\[CUI // Proprietary\]\[CUI // Proprietary\]')) "$(Short $r 200) ## $(Short $i 400)"
            $r = RunW $word 'SKW_Test.TW_Deck' 'SKP_DeckTextOverflowCheck'
            Check 'text overflow: the tight box' (($r -match '^1 overflow\(s\), 0 off the slide') -and ($r -match 'Tight box \| Text runs past the bottom of its box')) (Short $r)
            $r = RunW $word 'SKW_Test.TW_Deck' 'SKP_DeckLayoutDriftCheck'
            Check 'layout drift: the slide 2 title moved down and shrunk' (($r -match '^1 placeholder\(s\) drifted, 1 title') -and ($r -match '\| 2 \| Title \| 30 pt down, text 20 pt \(layout \d+ pt\)')) (Short $r)
            $p = Join-Path $fx3 'reset.pptx'
            $r = RunW $word 'SKW_Test.TW_Fix' "SKP_DeckResetPlaceholders|$p"
            $i = RunW $word 'SKW_Test.TW_Inspect3' $p
            Check 'reset placeholders: the title back in place and size' (($r -match '^1 placeholder\(s\) reset') -and ($i -match 'titleDy=0 titleSize=') -and ($i -notmatch 'titleSize=20 ')) "$(Short $r 200) ## $(Short $i 300)"
            $r = RunW $word 'SKW_Test.TW_Deck' 'SKP_DeckPictureCheck'
            Check 'picture check: one stretched (and so enlarged), one cropped' (($r -like '1 stretched, 1 enlarged, 1 cropped.*') -and ($r -match 'Stretched photo \| Stretched \| 100% too wide') -and ($r -match 'Cropped photo \| Cropped')) (Short $r 600)
            $p = Join-Path $fx3 'pictures.pptx'
            $r = RunW $word 'SKW_Test.TW_Fix' "SKP_DeckPictureAspectFix|$p"
            $i = RunW $word 'SKW_Test.TW_Inspect3' $p
            Check 'picture aspect fix: the stretched one back to 2:1 inside its box' (($r -match '^1 picture\(s\) fixed') -and ($i -match 'pic=100x50')) "$(Short $r 200) ## $(Short $i 300)"
            $r = RunW $word 'SKW_Test.TW_Deck' 'SKP_DeckColorCheck'
            Check 'color check: the off-theme text color with its nearest theme color' (($r -match '^[1-9]\d* color\(s\) not in the theme') -and ($r -match '#123456 \| Text \| 1 \| 2 \| ')) (Short $r 500)
            $r = RunW $word 'SKW_Test.TW_Deck' 'SKP_DeckLanguageCheck'
            Check 'language check: the French paragraph' (($r -match '^[1-9]\d* run\(s\) not in en-US') -and ($r -match 'fr-FR \| 1 \| Slide 2')) (Short $r)
            $p = Join-Path $fx3 'language.pptx'
            $r = RunW $word 'SKW_Test.TW_Fix' "SKP_DeckLanguageFix|$p"
            $i = RunW $word 'SKW_Test.TW_Inspect3' $p
            Check 'language fix: all text and the deck default in en-US' (($r -match 'set to en-US') -and ($i -match 'lang2=1033') -and ($i -match 'deflang=1033')) "$(Short $r 200) ## $(Short $i 400)"
            $r = RunW $word 'SKW_Test.TW_Deck' 'SKP_DeckLinksCheck'
            Check 'links check: the link into a Users folder is flagged, the web link is not' (($r -like '2 link(s), 1 broken or local, 0 embedded.*') -and ($r -match 'Hyperlink \| C:\\Users\\nobody\\Secret plan\.docx \| File not found\. Points into') -and ($r -match 'https://example\.com/ \| Web address')) (Short $r 600)
            $r = RunW $word 'SKW_Test.TW_Deck' 'SKP_DeckTableStyleCheck'
            Check 'table style check: one table off style and without a header row' ($r -like '2 table(s), 1 off style, 1 without a header row.*') (Short $r)
            $p = Join-Path $fx3 'tables.pptx'
            $r = RunW $word 'SKW_Test.TW_Fix' "SKP_DeckTableStyleFix|$p"
            $i = RunW $word 'SKW_Test.TW_Inspect3' $p
            Check 'table style fix: both tables in the team style' (($r -match '^1 table\(s\) restyled') -and ($i -match 'tables=\{5C22544A-7EE6-4342-B048-85BDC9FD1C3A\},\{5C22544A-7EE6-4342-B048-85BDC9FD1C3A\}')) "$(Short $r 200) ## $(Short $i 400)"
            $a = RunW $word 'SKW_Test.TW_Deck' 'SKP_DeckPictureCheck'
            $b = RunW $word 'SKW_Test.TW_Deck' 'SKP_DeckTableStyleCheck'
            $r = RunW $word 'SKW_Test.TW_Deck' 'SKP_DeckDeliveryCheck'
            Check '1.7.0: Deck Delivery Check runs the 21 deck checks into one report' (($r -like '21 check(s) run, * with findings*') -and ($r -match '## Deck Delivery Check / ') -and ($r -match '\| Pictures \| 1 stretched, 1 enlarged, 1 cropped') -and ($r -match '\| Table style \| 2 table\(s\), 1 off style') -and ($r -notmatch 'Could not run')) (Short $r 900)
            $fx = @(); foreach ($fn in @('SKP_DeckPictureCheck', 'SKP_DeckTableStyleCheck', 'SKP_DeckLayoutDriftCheck', 'SKP_DeckLanguageCheck', 'SKP_DeckMarkingCheck', 'SKP_DeckTextOverflowCheck')) { $fx += RunW $word 'SKW_Test.TW_Fixable' $fn }
            Check '1.7.0: each check says what its fix can put right (the offer rests on it)' (($fx -join ' ') -eq 'SKP_DeckPictureCheck=1 SKP_DeckTableStyleCheck=1 SKP_DeckLayoutDriftCheck=1 SKP_DeckLanguageCheck=1 SKP_DeckMarkingCheck=4 SKP_DeckTextOverflowCheck=-1') ($fx -join ' ')
            $mb = RunW $word 'SKW_Test.TW_MediaBrand'
            Check '1.6.0: the Deck Media List wears the Stationkeeper look (its own copy, frmSKWBrand)' (($mb -match '^band=603416 line=1CB8FF title=Deck Media List logo=True icon=3 page=FCF8F5') -and ($mb -match 'height=520 listTop=114')) $mb
            # 1.72.0 (LD-4): the same deck in the Technical Edit window's Format group.
            Remove-Item (Join-Path $work 'Deck 1.5 - edited*') -Force -ErrorAction SilentlyContinue
            $df = RunW $word 'SKW_Test.TW_DeckFormat172'
            Write-Output "DECKFORMAT172: $df"
            Check '1.72.0 (LD-4): the format checks wait to be asked, and one is read by itself' (($df -match '^open: [^#]*Format is not checked yet') -and ($df -match '## first=[^#]*\[deck:pictures //\][^#]* word=Check ##') -and ($df -match '## one=[^#]*\[deck:pictures 1/0/1\]') -and ($df -match '## one=[^#]*\[deck:tables //\]') -and ($df -notmatch 'ERROR')) $df
            Check '1.74.0 (D89): with one format check read, the line says how many are left, not that Format is not checked' (($df -match '## one=.*? line=(?:(?! ## ).)*\d+ of the format checks are not done yet: pick All Format Checks') -and ($df -notmatch '## one=.*? line=(?:(?! ## ).)*Format is not checked yet')) $df
            $dfa = ($df -split ' ## fix: ')[0]
            Check '1.72.0 (LD-4): all of them read: what has a fix, and what the checks only report' (($dfa -match '## all=.*?\[deck:footer 4/0/4\]') -and ($dfa -match '## all=.*?\[deck:places 1/0/1\]') -and ($dfa -match '## all=.*?\[deck:tables 1/0/1\]') -and ($dfa -match '## all=.*?\[deck:language 1/0/1\]') -and ($dfa -match '## all=.*?\[deck:pictures# 2/0/2\]') -and ($dfa -match '## all=.*?\[deck:tables# 1/0/1\]') -and ($dfa -match '## all=.*?\[deck:overflow# 1/0/1\]') -and ($dfa -match '## all=.*?\[deck:colors# [1-9]') -and ($dfa -notmatch '## all=.*?deck:all')) $df
            Check '1.72.0 (LD-4): five kinds fixed in one copy, none with a copy of its own, no comment for a format fix' (($df -match '## fix: Fixed (\d+) of \1: \1 format places') -and ($df -match '## after=[^#]*\[deck:footer 4/4/0\]') -and ($df -match '## after=[^#]*\[deck:pictures 1/1/0\]') -and ($df -match '## after=[^#]*\[deck:language 1/1/0\]') -and ($df -match ' copies=1 comments=0 test=True ##')) $df
            $dfc = ($df -split '## copy=')[-1]
            $i = RunW $word 'SKW_Test.TW_Inspect3' $dfc
            Check '1.72.0 (LD-4): the copy has them: footers, title back, picture 2:1, table style, language' (($i -match 'footers=\[CUI // Proprietary\]\[CUI // Proprietary\]\[CUI // Proprietary\]\[CUI // Proprietary\]') -and ($i -match 'titleDy=0 ') -and ($i -match 'pic=100x50') -and ($i -match 'tables=\{5C22544A-7EE6-4342-B048-85BDC9FD1C3A\},\{5C22544A-7EE6-4342-B048-85BDC9FD1C3A\}') -and ($i -match 'lang2=1033')) (Short $i 500)
            Check 'the open deck is unchanged by the fixes and the picture measuring' (($a -like '1 stretched, 1 enlarged, 1 cropped.*') -and ($b -like '2 table(s), 1 off style*')) "$(Short $a 100) ## $(Short $b 100)"
        }
        finally { [void](RunW $word 'SKW_Test.TW_CloseDeck') }
        $doc.Close([ref]0)
    }


    # 21. 1.6.0: the Stationkeeper look on the menu and admin; the ribbon tab add-in, added to and taken off a stand-in Startup folder.
    Invoke-WordJob -Root $Root -Job {
        param($word)
        $d = OpenDoc $word $sample
        $b = TR $word 'T_Brand'
        Write-Output "BRAND: $b"
        Check '1.6.0: the menu wears the Stationkeeper look: navy band, amber line, satellite, page color, controls moved under the band' (($b -match 'MENU band=603416 line=1CB8FF title=\S.* logo=True icon=3 page=FCF8F5 height=600 searchTop=72')) $b
        Check '1.6.0: the admin too, pages under the band' ($b -match 'ADMIN band=603416 line=1CB8FF title=Stationkeeper Macros Admin logo=True icon=3 page=FCF8F5 height=602 pagesTop=74') $b
        $d.Close([ref]0)
    }
    [string]$rib = Join-Path $Root 'build\Stationkeeper Ribbon.dotm'
    Check '1.6.0: the ribbon add-in is built' (Test-Path $rib) $rib
    Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem
    $zr = [IO.Compression.ZipFile]::OpenRead($rib)
    try {
        $names = @($zr.Entries | ForEach-Object { $_.FullName })
        $rd = New-Object IO.StreamReader($zr.GetEntry('customUI/customUI14.xml').Open()); $cui = $rd.ReadToEnd(); $rd.Close()
        $rd = New-Object IO.StreamReader($zr.GetEntry('_rels/.rels').Open()); $rr = $rd.ReadToEnd(); $rd.Close()
        $rd = New-Object IO.StreamReader($zr.GetEntry('[Content_Types].xml').Open()); $ctx = $rd.ReadToEnd(); $rd.Close()
    }
    finally { $zr.Dispose() }
    Check '1.6.0: the add-in holds the tab, its picture and the link to them' (($names -contains 'customUI/images/skIcon.png') -and ($cui -match 'label="Stationkeeper"') -and ($cui -match 'onAction="SKR_Menu"') -and ($cui -match 'onAction="SKR_Admin"') -and ($cui -match 'onAction="SKR_About"') -and ($cui -match 'idMso="ContextMenuText"') -and ($cui -match 'onAction="SKR_XsPlace"') -and ($cui -match 'onAction="SKR_XsBook"') -and ($cui -notmatch 'SKR_XsEvery') -and ($cui -match 'onAction="SKR_TeLower"') -and ($cui -match 'onAction="SKR_TeProper"') -and ($cui -match 'label="Insert Cross-reference" onAction="SKR_CrossRef"') -and ($cui -match 'label="Insert Field Code" onAction="SKR_FieldCode"') -and ($rr -match 'ui/extensibility" Target="customUI/customUI14.xml"') -and ($ctx -match 'Extension="png"')) (($names -join ', ') + ' ## ' + $rr)
    [string]$kitR = Join-Path $work 'Kit copy.dotm'
    [string]$ribR = Join-Path $work 'Stationkeeper Ribbon.dotm'
    [string]$fakeStart = Join-Path $work 'Startup stand-in'
    Copy-Item $kit $kitR -Force
    Copy-Item $rib $ribR -Force
    Remove-Item $fakeStart -Recurse -Force -ErrorAction SilentlyContinue
    [void](New-Item $fakeStart -ItemType Directory -Force)
    Invoke-WordJob -Root $Root -Job {
        param($word)
        $k = OpenDoc $word $kitR
        [void]$k.VBProject.VBComponents.Import([string](Join-Path $Root 'test\SK_Test.bas'))
        $r = TR1 $word 'T_Ribbon' $fakeStart
        Write-Output "RIBBON: $r"
        Check '1.6.0: StationkeeperRibbonInstall puts the add-in in the Startup folder and Word loads it' (($r -match '^install: The Stationkeeper tab is on Word''s ribbon') -and ($r -match 'file=True addin=installed=True probe=Stationkeeper Ribbon [\d.]+ same=True')) $r
        Check '1.15.0: the tab asks the menu it opens for its version and file, and says nothing when it is this release' ($r -match 'about=True behind=\[\] old=') $r
        Check '1.15.0: when the menu that opens is older, the tab names the version, the file and how to update that template' (($r -match 'old=\[The Stationkeeper menu that opens here is version 1\.9\.1, in: / C:\\Team\\Team Template\.dotm / +/ This tab came with version [\d.]+\.') -and ($r -match 'run StationkeeperMacrosInstall, then StationkeeperToolsInstall, and pick that template') -and ($r -match 'unknown=\[The Stationkeeper menu that opens here is an older version, ')) $r
        Check '1.6.0: StationkeeperRibbonRemove unloads it and deletes the file' (($r -match 'remove: The Stationkeeper tab is off') -and ($r -match 'after: file=False addin=none')) $r
        $ke = TR $word 'T_KitEntries'
        Check '1.6.0: the kit menu lists the ribbon pair' (($ke -match 'SK_Install\.StationkeeperRibbonInstall\[Add the Stationkeeper Tab to Word''s Ribbon/Install and add/1/True\]') -and ($ke -match 'SK_Install\.StationkeeperRibbonRemove\[')) $ke
        $k.Close([ref]0)
    }

}
catch {
    Check 'test run' $false ($_.Exception.Message + ' @ ' + $_.InvocationInfo.ScriptLineNumber)
}
finally {
    foreach ($l in @(Restore-PersonSettings $yours $kept)) { Check 'your settings put back' $false $l }
    Stop-Job $guard -ErrorAction SilentlyContinue; Remove-Job $guard -Force -ErrorAction SilentlyContinue
    if (Test-Path (Join-Path $work 'dialog.txt')) { Check 'no dialog stopped a step' $false ((Get-Content (Join-Path $work 'dialog.txt') -Raw) -replace '\s+', ' ') }
    # End only Excel started by automation during this run (never one a person opened).
    Get-CimInstance Win32_Process -Filter "Name='POWERPNT.EXE'" -ErrorAction SilentlyContinue |
        Where-Object { ($pptBefore -notcontains $_.ProcessId) -and ($_.CommandLine -match '/automation|-Embedding') } |
        ForEach-Object { Stop-Process -Id $_.ProcessId -Force -ErrorAction SilentlyContinue }
    Get-CimInstance Win32_Process -Filter "Name='EXCEL.EXE'" -ErrorAction SilentlyContinue |
        Where-Object { ($excelBefore -notcontains $_.ProcessId) -and ($_.CommandLine -match '/automation|-Embedding') } |
        ForEach-Object { Stop-Process -Id $_.ProcessId -Force -ErrorAction SilentlyContinue }
    Remove-ItemProperty 'HKCU:\Software\VB and VBA Program Settings\Stationkeeper Tools\Standards' -Name 'Team Sample Template.dotm' -ErrorAction SilentlyContinue
    Remove-ItemProperty 'HKCU:\Software\VB and VBA Program Settings\Stationkeeper Tools\Run' -Name 'quiet' -ErrorAction SilentlyContinue
    Write-Output ''
    Write-Output ("RESULT: {0} checks, {1} failed." -f $results.Count, $fails)
    $results | Set-Content (Join-Path $work 'test-results.txt')
}
