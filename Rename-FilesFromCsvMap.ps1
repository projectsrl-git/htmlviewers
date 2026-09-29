<#
.SYNOPSIS
    Renames the files of a directory according to a mapping held in a CSV: the
    current name is built from a template and a progressive id, the new name comes
    from a column.

.DESCRIPTION
    Each CSV row describes one file. The name it currently has on disk is assembled
    from -SourceTemplate, where {ID} is the progressive taken from -IdColumn and zero
    padded, {EXT} is the extension taken from -ExtColumn, {PREFIX} is -Prefix, and any
    other {Token} is the verbatim value of the column with that name. The name it must
    take is the value of -NameColumn.

        OID form   tf0005756.20260923.S001.V001.OID00001.json
        target     TF0005756_ACCOUNT.DEBIT.INT.GG_GB0010007_1.2

    -Reverse swaps the two, renaming from the column value back to the OID form,
    which is what a rollback needs.

    Nothing is renamed until the whole mapping has been read and checked. Two classes
    of problem are found before the first rename rather than halfway through:

      - two rows that would produce the same target name
      - a target name already taken by a file that is not the one being renamed

    Both abort the run unless -Force is given, because a rename that collides either
    fails or overwrites, and discovering that at row 4000 of 5000 leaves the directory
    in a state nobody can describe.

    The directory is indexed once, so deciding whether a name exists costs nothing per
    row instead of one filesystem probe each.

    Use -WhatIf for a dry run. Plain timestamped stdout, no prompts.

.PARAMETER CsvPath
    CSV holding the mapping.

.PARAMETER Directory
    Directory whose files are renamed.

.PARAMETER NameColumn
    Column holding the target name. Default original_object_name.

.PARAMETER IdColumn
    Column holding the progressive used by {ID}. Default object_id.

.PARAMETER ExtColumn
    Column holding the extension used by {EXT}, dot included. Default mime_type. Leave
    empty if the template has no {EXT}.

.PARAMETER Prefix
    Value substituted for {PREFIX}. Typically the feed stem, for instance
    tf0005756.20260923.S001.V001.

.PARAMETER SourceTemplate
    Template of the name on disk. Default '{PREFIX}.OID{ID}{EXT}'.

.PARAMETER IdPadding
    Width {ID} is zero padded to. Default 5, giving OID00001.

    Use 0 for automatic: the width is derived from the data instead of being stated,
    which removes the most common cause of a run finding nothing - a padding that does
    not match what the producing system used.

.PARAMETER PaddingBasis
    What the automatic width is derived from, when -IdPadding is 0.

      MaxId          (default) the number of digits of the largest id in the CSV.
                     This mirrors how a producer normally sizes the field: 46 rows
                     with ids up to 46 give width 2, ids up to 1200 give width 4.
      RowCount       the number of digits of the CSV row count. Differs from MaxId
                     whenever the ids are not a dense sequence starting at 1.
      DirectoryCount the number of digits of the file count in -Directory. Use it
                     when the directory holds exactly the files being renamed and the
                     CSV is a subset.

    A value longer than the computed width is never truncated: padding only adds.

.PARAMETER Reverse
    Rename from -NameColumn to the template form instead of the other way round.

.PARAMETER Force
    Proceed despite duplicate targets or names already taken. Colliding rows are
    still skipped, but the run is not aborted.

.PARAMETER Delimiter
    CSV delimiter. Default ';'.

.PARAMETER Encoding
    Charset used to read the CSV. Default windows-1252.

.PARAMETER LogFile
    Write every line to this file as well as to stdout. If it names an existing
    directory, a timestamped file is created inside it.

.PARAMETER SummaryOnly
    Suppress the per-file lines.

.PARAMETER MaxReport
    Maximum names listed per category. Default 30.

.EXAMPLE
    .\Rename-FilesFromCsvMap.ps1 -CsvPath .\map.csv -Directory G:\FEED\IN `
        -Prefix tf0005756.20260923.S001.V001 -WhatIf

.EXAMPLE
    .\Rename-FilesFromCsvMap.ps1 -CsvPath .\map.csv -Directory G:\FEED\IN `
        -Prefix tf0005756.20260923.S001.V001 -LogFile G:\FEED\_log

.EXAMPLE
    Width taken from the data rather than stated:

    .\Rename-FilesFromCsvMap.ps1 -CsvPath .\map.csv -Directory G:\FEED\IN `
        -Prefix tf0005756.20260923.S001.V001 -IdPadding 0 -PaddingBasis MaxId

.NOTES
    Windows PowerShell 5.1 and PowerShell 7 compatible.
    Exit codes: 0 completed, 2 completed with skipped rows, 1 error or aborted.
#>

[CmdletBinding(SupportsShouldProcess = $true, ConfirmImpact = 'Low')]
param(
    [Parameter(Mandatory = $true, Position = 0)]
    [string] $CsvPath,

    [Parameter(Mandatory = $true, Position = 1)]
    [string] $Directory,

    [string] $NameColumn = 'original_object_name',

    [string] $IdColumn = 'object_id',

    [string] $ExtColumn = 'mime_type',

    [string] $Prefix,

    [string] $SourceTemplate = '{PREFIX}.OID{ID}{EXT}',

    [int] $IdPadding = 5,

    [ValidateSet('MaxId', 'RowCount', 'DirectoryCount')]
    [string] $PaddingBasis = 'MaxId',

    [switch] $Reverse,

    [switch] $Force,

    [string] $Delimiter = ';',

    [string] $Encoding = 'windows-1252',

    [string] $LogFile,

    [switch] $SummaryOnly,

    [int] $MaxReport = 30
)

Set-StrictMode -Version 2.0
$ErrorActionPreference = 'Stop'

$script:LogWriter = $null

function Log {
    param([string] $Message)
    $line = '{0} {1}' -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'), $Message
    [Console]::Out.WriteLine($line)
    [Console]::Out.Flush()
    if ($script:LogWriter) { $script:LogWriter.WriteLine($line); $script:LogWriter.Flush() }
}

function Open-LogFile {
    param([string] $Path)
    if (-not $Path) { return }
    if (Test-Path -LiteralPath $Path -PathType Container) {
        $Path = Join-Path $Path ('rename-map-{0:yyyyMMdd-HHmmss}.log' -f (Get-Date))
    }
    else {
        $d = Split-Path -Parent $Path
        if ($d -and -not (Test-Path -LiteralPath $d)) { New-Item -ItemType Directory -Path $d -Force | Out-Null }
    }
    try {
        $script:LogWriter = New-Object System.IO.StreamWriter($Path, $false, (New-Object System.Text.UTF8Encoding($false)))
        $script:LogPath = (Get-Item -LiteralPath $Path).FullName
    }
    catch {
        [Console]::Out.WriteLine(('WARNING could not open log file {0}: {1}' -f $Path, $_.Exception.Message))
        $script:LogWriter = $null
    }
}

# A name, not a path: anything else is refused rather than interpreted.
function Test-BareName {
    param([string] $Name)
    if ([string]::IsNullOrWhiteSpace($Name)) { return $false }
    if ($Name.IndexOfAny([char[]]@('\', '/')) -ge 0) { return $false }
    if ($Name.Contains('..') -or $Name.Contains(':')) { return $false }
    if ($Name.IndexOfAny([System.IO.Path]::GetInvalidFileNameChars()) -ge 0) { return $false }
    return $true
}

$exitCode = 0

try {
    Open-LogFile -Path $LogFile

    if (-not (Test-Path -LiteralPath $CsvPath -PathType Leaf))       { throw "CSV not found: $CsvPath" }
    if (-not (Test-Path -LiteralPath $Directory -PathType Container)) { throw "Directory not found: $Directory" }
    if ($IdPadding -lt 0) { throw "-IdPadding cannot be negative (0 means automatic)." }

    $dir = (Get-Item -LiteralPath $Directory).FullName.TrimEnd('\', '/')

    # Import-Csv understands quoting, so a value containing the delimiter is read as
    # one field instead of splitting the row.
    $rows = @(Import-Csv -LiteralPath $CsvPath -Delimiter $Delimiter -Encoding ([string]$Encoding) -ErrorAction Stop)
    if ($rows.Count -eq 0) { throw "CSV has no data rows." }

    $header = @($rows[0].PSObject.Properties.Name)
    foreach ($c in @($NameColumn, $IdColumn)) {
        if ($header -notcontains $c) { throw ("Column '{0}' not found. Header is: {1}" -f $c, ($header -join ', ')) }
    }
    if ($ExtColumn -and $header -notcontains $ExtColumn) {
        throw ("Column '{0}' not found. Header is: {1}" -f $ExtColumn, ($header -join ', '))
    }

    Log ("START csv={0} rows={1:n0}" -f (Split-Path -Leaf $CsvPath), $rows.Count)
    Log ("  directory={0}" -f $dir)
    Log ("  template='{0}' prefix='{1}' idPadding={2}" -f $SourceTemplate, $Prefix, `
         $(if ($IdPadding -eq 0) { "auto ($PaddingBasis)" } else { [string]$IdPadding }))
    if ($ExtColumn) { Log ("  {{EXT}} <- column '{0}'" -f $ExtColumn) }
    Log ("  direction={0}" -f $(if ($Reverse) { "$NameColumn -> template" } else { "template -> $NameColumn" }))
    if ($script:LogWriter) { Log ("  log={0}" -f $script:LogPath) }

    # --- index the directory once -------------------------------------------
    $swIdx = [System.Diagnostics.Stopwatch]::StartNew()
    $index = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($f in [System.IO.Directory]::EnumerateFiles($dir)) {
        [void]$index.Add([System.IO.Path]::GetFileName($f))
    }
    $swIdx.Stop()
    Log ("  directoryIndexed files={0:n0} in {1:n1}s" -f $index.Count, $swIdx.Elapsed.TotalSeconds)

    # --- effective padding ---------------------------------------------------
    $pad = $IdPadding
    if ($pad -eq 0) {
        $basisValue = 0
        switch ($PaddingBasis) {

            'RowCount'       { $basisValue = $rows.Count; break }

            'DirectoryCount' { $basisValue = $index.Count; break }

            default {
                # Largest numeric id in the CSV. Non-numeric ids fall back to the
                # longest id as written, since there is nothing to count digits of.
                $maxId = 0; $maxLen = 0; $anyNumeric = $false
                foreach ($r in $rows) {
                    $v = ([string]$r.$IdColumn).Trim()
                    if ($v.Length -gt $maxLen) { $maxLen = $v.Length }
                    $n = 0
                    if ([int]::TryParse($v, [ref]$n)) {
                        $anyNumeric = $true
                        if ($n -gt $maxId) { $maxId = $n }
                    }
                }
                if ($anyNumeric) { $basisValue = $maxId } else { $pad = $maxLen }
                break
            }
        }

        if ($pad -eq 0) {
            $pad = [Math]::Max(1, ([string][Math]::Max(1, $basisValue)).Length)
            Log ("  idPadding=auto -> {0}  (basis {1} = {2:n0})" -f $pad, $PaddingBasis, $basisValue)
        }
        else {
            Log ("  idPadding=auto -> {0}  (basis: longest id as written, ids are not numeric)" -f $pad)
        }
    }

    # --- build and check the mapping before touching anything ---------------
    $plan = New-Object 'System.Collections.Generic.List[psobject]'
    $badRows = New-Object 'System.Collections.Generic.List[string]'
    $dupTargets = New-Object 'System.Collections.Generic.List[string]'
    $targetSeen = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    $sourceSeen = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    $rowNo = 1

    foreach ($r in $rows) {
        $rowNo++

        $idRaw = [string]$r.$IdColumn
        $name  = ([string]$r.$NameColumn).Trim()
        $ext   = if ($ExtColumn) { ([string]$r.$ExtColumn).Trim() } else { '' }

        if ([string]::IsNullOrWhiteSpace($idRaw) -or [string]::IsNullOrWhiteSpace($name)) {
            if ($badRows.Count -lt $MaxReport) { [void]$badRows.Add(("row {0}: empty id or name" -f $rowNo)) }
            continue
        }

        # The id is padded numerically when it is a number, verbatim otherwise.
        $idOut = $idRaw.Trim()
        $asInt = 0
        if ([int]::TryParse($idOut, [ref]$asInt)) { $idOut = $asInt.ToString().PadLeft($pad, '0') }

        $built = $SourceTemplate
        $built = $built.Replace('{PREFIX}', $Prefix)
        $built = $built.Replace('{ID}', $idOut)
        $built = $built.Replace('{EXT}', $ext)
        # Any remaining {Token} is the verbatim value of that column.
        foreach ($col in $header) {
            $built = $built.Replace('{' + $col + '}', ([string]$r.$col))
        }

        $from = if ($Reverse) { $name }  else { $built }
        $to   = if ($Reverse) { $built } else { $name }

        if (-not (Test-BareName $from) -or -not (Test-BareName $to)) {
            if ($badRows.Count -lt $MaxReport) { [void]$badRows.Add(("row {0}: not a bare file name" -f $rowNo)) }
            continue
        }

        if (-not $targetSeen.Add($to)) {
            if ($dupTargets.Count -lt $MaxReport) { [void]$dupTargets.Add(("row {0}: target already produced by an earlier row" -f $rowNo)) }
            continue
        }
        [void]$sourceSeen.Add($from)

        $plan.Add([pscustomobject]@{ Row = $rowNo; From = $from; To = $to })
    }

    Log ("  mappingRows={0:n0} unusable={1:n0} duplicateTargets={2:n0}" -f `
         $plan.Count, $badRows.Count, $dupTargets.Count)

    # A target already on disk that is not itself being renamed away would be
    # overwritten or make the rename fail.
    $blocked = New-Object 'System.Collections.Generic.List[string]'
    foreach ($p in $plan) {
        if ($index.Contains($p.To) -and -not $sourceSeen.Contains($p.To)) {
            if ($blocked.Count -lt $MaxReport) { [void]$blocked.Add(("row {0}: target name already exists on disk" -f $p.Row)) }
        }
    }
    if ($blocked.Count -gt 0) { Log ("  targetsAlreadyOnDisk={0:n0}" -f $blocked.Count) }

    foreach ($pair in @(@{ N = 'unusable rows'; L = $badRows }, @{ N = 'duplicate targets'; L = $dupTargets }, @{ N = 'targets already on disk'; L = $blocked })) {
        if ($pair.L.Count -gt 0) {
            Log ("  {0}:" -f $pair.N)
            foreach ($x in $pair.L) { Log ("    {0}" -f $x) }
        }
    }

    if (($dupTargets.Count -gt 0 -or $blocked.Count -gt 0) -and -not $Force) {
        Log  "  ABORTED nothing was renamed: resolve the collisions or re-run with -Force"
        Log  "END exit=1"
        exit 1
    }

    # --- rename --------------------------------------------------------------
    $renamed = 0; $missing = 0; $skipped = 0; $failed = 0
    $listMissing = New-Object 'System.Collections.Generic.List[string]'
    $swAct = [System.Diagnostics.Stopwatch]::StartNew()

    foreach ($p in $plan) {
        if (-not $index.Contains($p.From)) {
            $missing++
            if ($listMissing.Count -lt $MaxReport) { [void]$listMissing.Add($p.From) }
            if (-not $SummaryOnly) { Log ("  SKIP  {0}  (source not found)" -f $p.From) }
            continue
        }
        if ($index.Contains($p.To) -and -not $sourceSeen.Contains($p.To)) {
            $skipped++
            if (-not $SummaryOnly) { Log ("  SKIP  {0}  (target exists)" -f $p.To) }
            continue
        }

        try {
            if ($PSCmdlet.ShouldProcess((Join-Path $dir $p.From), "Rename to $($p.To)")) {
                [System.IO.File]::Move((Join-Path $dir $p.From), (Join-Path $dir $p.To))
                [void]$index.Remove($p.From)
                [void]$index.Add($p.To)
                $renamed++
                if (-not $SummaryOnly) { Log ("  REN   {0}  ->  {1}" -f $p.From, $p.To) }
            }
        }
        catch {
            $failed++
            Log ("  FAIL  {0}: {1}" -f $p.From, $_.Exception.Message)
        }
    }
    $swAct.Stop()

    Log "SUMMARY"
    Log ("  renamed={0:n0}" -f $renamed)
    Log ("  sourceNotFound={0:n0}" -f $missing)
    Log ("  skippedTargetExists={0:n0}" -f $skipped)
    Log ("  unusableRows={0:n0}" -f $badRows.Count)
    Log ("  duplicateTargets={0:n0}" -f $dupTargets.Count)
    Log ("  failed={0:n0}" -f $failed)
    Log ("  elapsed index={0:n1}s rename={1:n1}s" -f $swIdx.Elapsed.TotalSeconds, $swAct.Elapsed.TotalSeconds)

    if ($listMissing.Count -gt 0) {
        Log "  source not found:"
        foreach ($x in $listMissing) { Log ("    {0}" -f $x) }
        if ($missing -gt $listMissing.Count) { Log ("    ... +{0} more" -f ($missing - $listMissing.Count)) }
        if ($plan.Count -gt 0) { Log ("  NOTE the first name looked for was: {0}" -f $plan[0].From) }
        Log  "  NOTE compare it with a real file name and adjust -Prefix, -SourceTemplate or -IdPadding"
    }

    if ($failed -gt 0) { $exitCode = 1 }
    elseif ($missing -gt 0 -or $skipped -gt 0 -or $badRows.Count -gt 0 -or $dupTargets.Count -gt 0) { $exitCode = 2 }

    Log ("END exit={0}" -f $exitCode)
}
catch {
    Log ("ERROR {0}" -f $_.Exception.Message)
    Log  "END exit=1"
    if ($script:LogWriter) { $script:LogWriter.Flush(); $script:LogWriter.Dispose() }
    exit 1
}
finally {
    if ($script:LogWriter) { $script:LogWriter.Flush(); $script:LogWriter.Dispose(); $script:LogWriter = $null }
}

exit $exitCode
