# LD-1: tries the PowerPoint tools on a made-up deck of several hundred slides (open item 300; claude/stationkeeper-
# technical-editing-direction.md, "Large PowerPoint decks"). How long does reading every word take, four ways; how long does
# each deck check take; does a word changed inside bold stay bold; does a slide comment hold; does Show land on the words.
# Uses made-up decks only, in work\large-deck. Ships nothing. Close PowerPoint first: it stops when a deck is open.
# Needs the built kit (build.ps1) and a Python with python-pptx (the app's venv).
#   powershell -ExecutionPolicy Bypass -File tools\trial_large_deck.ps1 -Python C:\...\venv\Scripts\python.exe
param([string]$Python = 'python', [int[]]$Slides = @(40, 400), [switch]$NoChecks)
$ErrorActionPreference = 'Stop'
[string]$Root = Split-Path -Parent $PSScriptRoot
. (Join-Path $PSScriptRoot 'wordjob.ps1')
. (Join-Path $PSScriptRoot 'keepset.ps1')
if (Get-Process POWERPNT -ErrorAction SilentlyContinue) { throw 'Close PowerPoint first, then run this again. The trial never touches an open deck.' }
[string]$dir = Join-Path $Root 'work\large-deck'
if (Test-Path $dir) { Remove-Item $dir -Recurse -Force }
[void](New-Item -ItemType Directory -Force $dir)
# A copy of the kit under a name of its own, so nothing kept for the real one is read or changed.
[string]$kit = Join-Path $dir 'Large deck trial.dotm'
Copy-Item (Join-Path $Root 'build\Stationkeeper Macros Kit.dotm') $kit
$out = Join-Path $dir 'result.txt'
function Say([string]$s) { $l = '{0:HH:mm:ss}  {1}' -f (Get-Date), ($s -replace "`r(?!`n)", "`r`n"); Write-Output $l; Add-Content $out $l -Encoding UTF8 }

$checks = 'TextLeftovers', 'BannedPhrases', 'AcronymCheck', 'FontAudit', 'SmallText', 'AltTextAudit', 'OffSlideObjects', 'TitlesCheck', 'EmptyPlaceholders',
    'TemplateCheck', 'OverlapCheck', 'SlideNumberCheck', 'MarkingCheck', 'TextOverflowCheck', 'LayoutDriftCheck', 'PictureCheck', 'ColorCheck', 'LanguageCheck',
    'LinksCheck', 'TableStyleCheck', 'SlideLimit'
$linkKey = 'HKCU:\Software\VB and VBA Program Settings\Stationkeeper Tools\Link'
$yours = Join-Path $Root 'work\your-settings-trial.json'
$kept = Save-PersonSettings $yours (Join-Path $Root 'work') @(, @{ Key = $linkKey; Name = 'folder' })
try {
    Set-PersonValue $linkKey 'folder' ''          # no linked effort: its rules are not part of this
    foreach ($n in $Slides) {
        [string]$deck = Join-Path $dir "Kestrel $n.pptx"
        Say "===== $n slides"
        $ErrorActionPreference = 'Continue'       # a warning from Python is words here, not a stop
        $made = & $Python (Join-Path $PSScriptRoot 'make_large_deck.py') $deck --slides $n 2>&1 | Out-String
        $ErrorActionPreference = 'Stop'
        if (-not (Test-Path $deck)) { throw "The deck was not made: $made" }
        Say $made.Trim()
        [string]$zipDir = Join-Path $dir "zip $n"
        [void](New-Item -ItemType Directory -Force $zipDir)
        Invoke-WordJob -Root $Root -Job {
            param($word)
            $a = $kit; $b = $false; $c = $true
            $d = $word.Documents.Open([ref]$a, [ref]$b, [ref]$c)
            [void]$d.VBProject.VBComponents.Import([string](Join-Path $Root 'test\SKP_Trial.bas'))
            function T([string]$fn, [string]$arg = '') { $v = $arg; Say ([string]$word.Run("SKP_Trial.$fn", [ref]$v)) }
            try {
                T 'TL_Open' $deck
                T 'TL_Prepare'
                T 'TL_ReadShapes'
                T 'TL_ReadShapes'
                T 'TL_ReadRuns'
                T 'TL_ReadSmartArt'
                T 'TL_ReadXml' (Join-Path $dir "Kestrel $n.xml")
                T 'TL_ReadZip' $zipDir
                T 'TL_WordScan'
                if (-not $NoChecks) { foreach ($k in $checks) { T 'TL_Check' "SKP_Deck$k" } }
                T 'TL_Show'
                T 'TL_Change'
                T 'TL_ChangeAll'
                T 'TL_Comments' "$n"
                T 'TL_Save' (Join-Path $dir "Kestrel $n - edited.pptx")
            }
            finally { T 'TL_Close' }
        }
    }
}
finally {
    foreach ($l in @(Restore-PersonSettings $yours $kept)) { Say "NOT PUT BACK: $l" }
    Say 'done'
}
Write-Output "Written to $out"
