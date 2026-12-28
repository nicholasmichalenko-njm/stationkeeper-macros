# The person's own settings, kept while the tests or a trial run and put back after (open item D77).
# They are written to a file before anything changes, so a run that is stopped part way loses nothing: the next run reads
# that file. A folder inside the tests' own work folder is never the person's own.
# Each setting is a table with Key (the registry key) and Name (the value's name).

function Get-PersonValue([string]$Key, [string]$Name) {
    try { [string](Get-ItemProperty $Key -Name $Name -ErrorAction Stop).$Name } catch { '' }
}
function Set-PersonValue([string]$Key, [string]$Name, [string]$Value) {
    if ($Value) {
        if (-not (Test-Path $Key)) { [void](New-Item $Key -Force) }
        Set-ItemProperty $Key -Name $Name -Value $Value
    }
    elseif (Get-PersonValue $Key $Name) { Remove-ItemProperty $Key -Name $Name }
}
function Test-InWork([string]$Value, [string]$Work) {
    ($Value.Replace('/', '\').TrimEnd('\') + '\').StartsWith($Work.Replace('/', '\').TrimEnd('\') + '\', [StringComparison]::OrdinalIgnoreCase)
}

# Reads each setting, writes them all to $File and returns them. A file left by a stopped run gives the value of a setting
# the tests had changed; one the person has set again since is taken as it is now.
function Save-PersonSettings([string]$File, [string]$Work, [object[]]$Settings) {
    $left = @{}
    if (Test-Path -LiteralPath $File) {
        try { foreach ($o in @(Get-Content -LiteralPath $File -Raw | ConvertFrom-Json)) { foreach ($x in @($o)) { $left["$($x.Key)|$($x.Name)"] = [string]$x.Value } } } catch { }
    }
    $kept = @(foreach ($s in $Settings) {
        $v = Get-PersonValue $s.Key $s.Name
        if (-not $v -or (Test-InWork $v $Work)) { $v = [string]$left["$($s.Key)|$($s.Name)"] }
        if ($v -and (Test-InWork $v $Work)) { $v = '' }
        [pscustomobject]@{ Key = $s.Key; Name = $s.Name; Value = $v }
    })
    New-Item -ItemType Directory -Force (Split-Path $File) | Out-Null
    ConvertTo-Json -InputObject $kept | Set-Content -LiteralPath $File -Encoding UTF8
    $kept
}

# Puts each one back; one that cannot be put back does not stop the others. The file goes only when all are back.
# Returns a line for each that is not.
function Restore-PersonSettings([string]$File, [object[]]$Kept) {
    $bad = @(foreach ($k in $Kept) {
        try { Set-PersonValue $k.Key $k.Name $k.Value } catch { "$($k.Name): $($_.Exception.Message)"; continue }
        if ((Get-PersonValue $k.Key $k.Name) -ne $k.Value) { "$($k.Name): not put back" }
    })
    if ($bad.Count -eq 0) { Remove-Item -LiteralPath $File -Force -ErrorAction SilentlyContinue }
    $bad
}
