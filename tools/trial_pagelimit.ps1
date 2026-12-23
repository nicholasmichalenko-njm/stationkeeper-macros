# A trial in Word before Fit to Page Limit is relied on (claude/stationkeeper-where-things-stand-direction.md, "Try in Word
# first"): is counting again steady, how long does it take on a long volume, does Undo put a style change back, does Word's
# page count match the PDF it makes. Uses a made-up document only; nothing is saved. Run: powershell -File tools\trial_pagelimit.ps1
param([int]$Paragraphs = 1500)
$ErrorActionPreference = 'Stop'
$Root = Split-Path -Parent $PSScriptRoot
. (Join-Path $PSScriptRoot 'wordjob.ps1')
Invoke-WordJob -Root $Root -JobArgs @($Paragraphs) -Job {
    param($word, $n)
    function Timed([string]$what, [scriptblock]$do) {
        $w = [Diagnostics.Stopwatch]::StartNew(); $r = & $do; Write-Output ("{0}: {1} ({2:n2} s)" -f $what, $r, $w.Elapsed.TotalSeconds)
    }
    $d = $word.Documents.Add()
    $line = 'The Kestrel survey team maps the shore, records each marker and reports the depth of the channel to the ground station before the tide turns. The crew then checks every reading against the chart and sends the file to the plan office.'
    $text = (1..$n | ForEach-Object { if ($_ % 40 -eq 1) { "Part $_" } else { $line } }) -join "`r"
    $d.Content.Text = $text
    $h = $d.Styles.Item(-2); $s = $d.Styles.Item(-1)
    for ($i = 1; $i -le $n; $i += 40) { $d.Paragraphs.Item($i).Style = $h }
    $s.Font.Size = 12; $s.ParagraphFormat.SpaceAfter = 12
    $count = { $d.Repaginate(); $d.ComputeStatistics(2) }
    1..3 | ForEach-Object { Timed "count $_" $count }
    $pages = & $count
    $bad = 0; $hidden = 0; $w = [Diagnostics.Stopwatch]::StartNew()
    for ($p = 2; $p -le $pages; $p++) {
        $r = $d.GoTo(1, 1, $p)
        if ($r.Information(3) -ne $p) { $bad++ }
        if ($r.Information(6) -lt 0) { $hidden++ }
    }
    Write-Output ("Go To: {0} of {1} pages wrong, {2} with no position ({3:n2} s)" -f $bad, $pages, $hidden, $w.Elapsed.TotalSeconds)
    $w.Restart(); $k = 0
    foreach ($q in $d.Paragraphs) { $k += [int]($q.Range.Font.Size -gt 0) }
    Write-Output ("reading {0} paragraphs from outside Word (slower than a macro): {1:n2} s" -f $k, $w.Elapsed.TotalSeconds)
    $u = $word.UndoRecord
    $u.StartCustomRecord('Trial: size'); $s.Font.Size = 11; $u.EndCustomRecord()
    Timed 'after size 11' $count
    $u.StartCustomRecord('Trial: space'); $s.ParagraphFormat.SpaceAfter = 6; $u.EndCustomRecord()
    Timed 'after space 6' $count
    $u.StartCustomRecord('Trial: margin'); $d.Sections.Item(1).PageSetup.TopMargin = 54; $u.EndCustomRecord()
    Timed 'after top margin 0.75' $count
    $now = & $count
    [string]$pdf = Join-Path $env:TEMP 'skw_trial_pagelimit.pdf'
    $d.ExportAsFixedFormat($pdf, 17)
    $in = [regex]::Matches([Text.Encoding]::GetEncoding(28591).GetString([IO.File]::ReadAllBytes($pdf)), '/Type\s*/Page(?![a-zA-Z])').Count
    Remove-Item $pdf
    Write-Output "PDF pages $in, Word pages $now, same: $($in -eq $now)"
    foreach ($x in 'margin', 'space', 'size') {
        $ok = $d.Undo(1)
        Write-Output "undo $x`: returned $ok, size $($s.Font.Size), after $($s.ParagraphFormat.SpaceAfter), top $($d.Sections.Item(1).PageSetup.TopMargin), pages $(& $count)"
    }
    Write-Output "back to the first count: $((& $count) -eq $pages)"
    [void]$d.Redo(1)
    Write-Output "redo puts the size change back: $($s.Font.Size -eq 11)"
    $d.Close([ref]0)
}
