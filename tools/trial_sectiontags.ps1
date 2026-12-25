# Trials in Word for the sections' hidden tags (open item 274; claude/stationkeeper-hidden-tags-direction.md, "Word trials").
# Which shape of bookmark lives through what people do to a heading: over the words, over the words and the paragraph mark, or
# an empty one at the start. Uses made-up documents only; nothing is saved. It uses the clipboard. Run: powershell -File tools\trial_sectiontags.ps1
# Result in Word 16, 2026-12-25: 'line' stays on the right heading in every one but a tracked move once it is accepted, so it is
# the shape in use; 'words' is lost when they are typed over; 'empty' ends up on the next heading after a move.
$ErrorActionPreference = 'Stop'
$Root = Split-Path -Parent $PSScriptRoot
. (Join-Path $PSScriptRoot 'wordjob.ps1')
Invoke-WordJob -Root $Root -Job {
    param($word)
    $typed = $word.Options.ReplaceSelection            # his own setting, put back at the end
    $word.Options.ReplaceSelection = $true
    $tag = '_SKH00000002'
    # Three headings, each with a line under it; the tag is on the second.
    function Draft([string]$shape) {
        $d = $word.Documents.Add()
        $d.TrackRevisions = $false
        $d.Content.Text = "Approach`rFirst words.`rStaff`rSecond words.`rSchedule`rLast words."
        foreach ($i in 1, 3, 5) { $d.Paragraphs.Item($i).Style = $d.Styles.Item(-2) }
        $r = $d.Paragraphs.Item(3).Range
        if ($shape -eq 'words') { $r = $d.Range($r.Start, $r.End - 1) }
        if ($shape -eq 'empty') { $r = $d.Range($r.Start, $r.Start) }
        $d.Bookmarks.ShowHidden = $true
        [void]$d.Bookmarks.Add($tag, $r)
        $d
    }
    function Pick($d, [int]$a, [int]$b) { $d.Activate(); $d.Range($a, $b).Select() }
    # Where the tag is now, by the paragraph its start is in.
    function Tagged($d) {
        $d.Bookmarks.ShowHidden = $true
        if (-not $d.Bookmarks.Exists($tag)) { return 'LOST' }
        $b = $d.Bookmarks.Item($tag).Range
        $p = $b.Paragraphs.Item(1).Range.Text.Trim()
        'on [{0}] covering [{1}]' -f $p, ([string]$b.Text).Replace("`r", '/')
    }
    $do = [ordered]@{
        'the words picked and typed over' = { param($d) $r = $d.Paragraphs.Item(3).Range; Pick $d $r.Start ($r.End - 1); $word.Selection.TypeText('Crew') }
        'the whole line picked and typed over' = { param($d) $r = $d.Paragraphs.Item(3).Range; Pick $d $r.Start $r.End; $word.Selection.TypeText('Crew'); $word.Selection.TypeParagraph(); $d.Paragraphs.Item(3).Style = $d.Styles.Item(-2) }
        'new words typed after, the old deleted' = { param($d) $r = $d.Paragraphs.Item(3).Range; Pick $d ($r.End - 1) ($r.End - 1); $word.Selection.TypeText('Crew'); [void]$d.Range($r.Start, $r.Start + 5).Delete() }
        'Backspace from the end, then typed' = { param($d) $r = $d.Paragraphs.Item(3).Range; Pick $d ($r.End - 1) ($r.End - 1); 1..5 | ForEach-Object { $word.Selection.TypeBackspace() }; $word.Selection.TypeText('Crew') }
        'one word added in front' = { param($d) $r = $d.Paragraphs.Item(3).Range; Pick $d $r.Start $r.Start; $word.Selection.TypeText('Our ') }
        'Enter pressed at its start' = { param($d) $r = $d.Paragraphs.Item(3).Range; Pick $d $r.Start $r.Start; $word.Selection.TypeParagraph() }
        'moved down in Outline view (as in the Navigation pane)' = { param($d) $word.ActiveWindow.View.Type = 2; $d.Range($d.Paragraphs.Item(3).Range.Start, $d.Paragraphs.Item(4).Range.End).Relocate(1); $word.ActiveWindow.View.Type = 3 }
        'the section cut and pasted at the end' = { param($d) $a = $d.Paragraphs.Item(3).Range.Start; $b = $d.Paragraphs.Item(4).Range.End; $d.Content.InsertParagraphAfter(); $d.Range($a, $b).Cut(); $d.Range($d.Content.End - 1, $d.Content.End - 1).Paste() }
    }
    foreach ($track in $false, $true) {
        Write-Output ("== Track Changes {0}" -f $(if ($track) { 'on, then every change accepted' } else { 'off' }))
        foreach ($what in $do.Keys) {
            foreach ($shape in 'words', 'line', 'empty') {
                $d = Draft $shape
                try {
                    $d.TrackRevisions = $track
                    & $do[$what] $d
                    $now = Tagged $d
                    if ($track) { $d.TrackRevisions = $false; $n = $d.Revisions.Count; $d.Revisions.AcceptAll(); $now = "$now; $n changes; accepted: $(Tagged $d)" }
                }
                catch { $now = "could not try: $($_.Exception.Message)" }
                Write-Output ("{0} | {1} | {2}" -f $what, $shape, $now)
                $d.Close([ref]0)
            }
        }
    }
    $word.Options.ReplaceSelection = $typed
}
