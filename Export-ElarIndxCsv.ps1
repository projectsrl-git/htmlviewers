<#
.SYNOPSIS
    Extracts INDX files back into the flat CSV and the content files they were built
    from, either one CSV per input or a single merged CSV for a whole directory.

.DESCRIPTION
    Reverses the legacy pipeline. For every document it collects the metadata
    elements into one CSV row, and optionally decodes ELAR:Content back into a file on
    disk, writing that file's path into the CSV. The result is an input set that
    should regenerate the original INDX, modulo the defects the original carries.

    With -Merge every matching INDX in the directory contributes its rows to one CSV.
    The header is the union of the elements seen across all files, in order of first
    appearance, and a row leaves empty any column its own file did not have. A source
    column records which file each row came from, so a merged file stays traceable
    back to its origin.

    Reading is streaming and the Base64 payload is decoded straight to disk, so file
    size is not a constraint. The metadata rows are held in memory until the CSV is
    written: per file that is negligible, and when merging it grows with the total
    document count rather than with the bytes, which for these feeds means a few MB.

    Structure is not assumed. The INDX nests containers - ELAR:Data holds
    ELAR:Document, which holds ContentName, HashValue, DSAK and Content - so the
    reader takes text where text exists and ignores elements that only hold other
    elements.

    The file must parse: repair it first if it does not. A parse failure is reported
    with line and column, and in merge mode the other files still proceed.

.PARAMETER Path
    File, directory, or wildcard.

.PARAMETER Filter
    Wildcard applied when Path names a directory. Default *INDX*.

.PARAMETER Merge
    Write one CSV containing the rows of every input file instead of one CSV each.

.PARAMETER CsvOut
    Destination CSV. Required conceptually with -Merge, where it defaults to
    indx-merged.csv in the current directory. Without -Merge it names the single
    output and may only be used with a single input file; otherwise each input gets
    its own .csv alongside it.

.PARAMETER SourceColumn
    Name of the column holding the originating file name in merge mode. Default
    SourceFile. Ignored without -Merge.

.PARAMETER NoSourceColumn
    Do not add the source column when merging.

.PARAMETER ContentDir
    Directory for the decoded payloads. When given, ELAR:Content in the CSV holds the
    path of the decoded file instead of being left empty. The extension comes from
    ELAR:DSAK when present, otherwise .bin. A name already taken by a different
    document gets a -1, -2 suffix, and the count is reported: across several INDX
    files the same document id can legitimately appear twice.

.PARAMETER PropertiesOut
    Writes a properties file with an identity mapping - tagNameMapping.<COLUMN> for
    every column found, plus input.doc_id_reference - as a starting point for a
    regeneration. In merge mode it covers the union of the columns.

.PARAMETER FamilyType
    Prefix used in the generated properties file. Default CLIAC@DT.

.PARAMETER DocIdTag
    Element treated as the document id, used to name content files and to fill
    input.doc_id_reference. Default RecordId; UniqueReportID is the usual alternative.

.PARAMETER UniqueKeyWhereCondition
    Name of the element holding the key. When given, a .txt is written next to the CSV
    with a ready-to-paste SQL IN clause listing every key. In merge mode it covers all
    files at once, which is usually the point: one query for the whole delivery.

.PARAMETER WhereOut
    Destination for the IN clause. Defaults to the CSV path with .where.txt appended.

.PARAMETER WhereColumnName
    Column name to use inside the SQL clause. Defaults to the local name of the key
    element.

.PARAMETER MaxInItems
    Maximum values per IN list. Default 1000, Oracle's limit on expressions in an IN
    clause. Beyond it the clause is split into several IN lists combined with OR.

.PARAMETER KeepPrefix
    Keep the namespace prefix in the CSV header, so the column is ELAR:RecordId rather
    than RecordId.

.PARAMETER NewlineInValue
    What to do with a value containing a line break: SPACE (default), STRIP, or KEEP.
    KEEP produces a CSV that is formally correct but spans several physical lines per
    record, which a line-oriented reader splits into different records.

.PARAMETER NoVerify
    Skip the verification pass over each CSV written.

.PARAMETER Separator
    CSV separator. Default ';'.

.PARAMETER ContentElement
    Local name of the payload element. Default Content.

.PARAMETER DocElement
    Local name of the element delimiting one document. Default Doc.

.PARAMETER Encoding
    Charset used to read the INDX and write the CSV. Default windows-1252.

.PARAMETER MaxDocs
    Stop after this many documents per file. 0 means all.

.EXAMPLE
    .\Export-ElarIndxCsv.ps1 -Path "G:\ELAR\OUT\CMOD\S210969_CLIAC" -Merge `
        -CsvOut .\all-indx.csv

.EXAMPLE
    .\Export-ElarIndxCsv.ps1 -Path "G:\ELAR\OUT\CMOD\S210969_CLIAC" -Merge `
        -CsvOut .\all.csv -ContentDir .\payload -UniqueKeyWhereCondition UniqueReportID

.NOTES
    Windows PowerShell 5.1 and PowerShell 7 compatible. Read-only on the INDX files.
    Exit codes: 0 completed, 2 completed with warnings, 1 error on at least one file.
#>

[CmdletBinding()]
param(
    [Parameter(Mandatory = $true, Position = 0)]
    [string[]] $Path,

    [string] $Filter = '*INDX*',

    [switch] $Merge,

    [string] $CsvOut,

    [string] $SourceColumn = 'SourceFile',

    [switch] $NoSourceColumn,

    [string] $ContentDir,

    [string] $PropertiesOut,

    [string] $FamilyType = 'CLIAC@DT',

    [string] $DocIdTag = 'RecordId',

    [string] $UniqueKeyWhereCondition,

    [string] $WhereOut,

    [string] $WhereColumnName,

    [int] $MaxInItems = 1000,

    [switch] $KeepPrefix,

    [ValidateSet('KEEP', 'SPACE', 'STRIP')]
    [string] $NewlineInValue = 'SPACE',

    [switch] $NoVerify,

    [string] $Separator = ';',

    [string] $ContentElement = 'Content',

    [string] $DocElement = 'Doc',

    [string] $Encoding = 'windows-1252',

    [int] $MaxDocs = 0
)

Set-StrictMode -Version 2.0
$ErrorActionPreference = 'Stop'

function Log {
    param([string] $Message)
    [Console]::Out.WriteLine(('{0} {1}' -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'), $Message))
    [Console]::Out.Flush()
}

function Get-DisplayName {
    param([string] $Name)
    if ($KeepPrefix) { return $Name }
    $i = $Name.IndexOf(':')
    if ($i -ge 0) { return $Name.Substring($i + 1) }
    return $Name
}

# ---------------------------------------------------------------------------
# Parsing: one INDX in, rows and column order out. Nothing is written here, so
# the same routine serves both the per-file and the merged output.
# ---------------------------------------------------------------------------

function Read-IndxRows {
    param(
        [System.IO.FileInfo]   $File,
        [System.Text.Encoding] $Enc
    )

    $fs = $null; $sr = $null; $reader = $null

    $columns = New-Object 'System.Collections.Generic.List[string]'
    $colSet  = New-Object 'System.Collections.Generic.HashSet[string]'
    $colFull = @{}
    $collide = New-Object 'System.Collections.Generic.List[string]'
    $rows    = New-Object 'System.Collections.Generic.List[hashtable]'

    $docs = 0; $payloads = 0; $payloadBytes = 0L
    $newlineValues = 0; $emptyDocId = 0; $contentClashes = 0
    $parseError = $null

    try {
        $fs = New-Object System.IO.FileStream($File.FullName,
                  [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read,
                  [System.IO.FileShare]::ReadWrite, 1048576)
        # Explicit charset: the declaration in these files is not reliable.
        $sr = New-Object System.IO.StreamReader($fs, $Enc, $false, 1048576)

        $set = New-Object System.Xml.XmlReaderSettings
        $set.DtdProcessing    = [System.Xml.DtdProcessing]::Prohibit
        $set.IgnoreWhitespace = $true
        $set.IgnoreComments   = $true
        $reader = [System.Xml.XmlReader]::Create($sr, $set)

        $cur = $null; $pending = $null
        $sw = [System.Diagnostics.Stopwatch]::StartNew()
        $nextTick = 10.0
        $stop = $false

        while (-not $stop -and $reader.Read()) {

            switch ($reader.NodeType) {

                ([System.Xml.XmlNodeType]::Element) {
                    $local = $reader.LocalName
                    $name  = $reader.Name

                    if ($local -eq $DocElement) {
                        $docs++
                        $cur = @{}
                        $pending = $null

                        if ($sw.Elapsed.TotalSeconds -ge $nextTick) {
                            $nextTick = $sw.Elapsed.TotalSeconds + 10
                            $pct = if ($File.Length -gt 0) { ($fs.Position / [double]$File.Length) * 100 } else { 0 }
                            Log ("    ... {0:n0}% {1:n0} documents" -f $pct, $docs)
                        }
                        break
                    }

                    if ($null -eq $cur) { break }

                    if ($local -eq $ContentElement) {
                        $disp = Get-DisplayName -Name $name
                        if (-not $colSet.Contains($disp)) {
                            [void]$colSet.Add($disp); $columns.Add($disp); $colFull[$disp] = $name
                        }

                        if (-not $ContentDir) {
                            if (-not $reader.IsEmptyElement) { $reader.Skip() }
                            break
                        }
                        if ($reader.IsEmptyElement) { $cur[$disp] = ''; break }

                        # The id element precedes Content in the template.
                        $idKey = @($cur.Keys | Where-Object { $_ -like ('*:' + $DocIdTag) -or $_ -eq $DocIdTag }) |
                                 Select-Object -First 1
                        $id = if ($idKey) { [string]$cur[$idKey] } else { '' }
                        if ([string]::IsNullOrEmpty($id)) { $id = ('doc{0:D6}' -f $docs); $emptyDocId++ }

                        $dsakKey = @($cur.Keys | Where-Object { $_ -like '*:DSAK' -or $_ -eq 'DSAK' }) |
                                   Select-Object -First 1
                        $extRaw = if ($dsakKey) { [string]$cur[$dsakKey] } else { '' }
                        $ext = if ($extRaw.Trim()) { '.' + $extRaw.Trim().ToLowerInvariant() } else { '.bin' }

                        $safeId  = $id -replace '[\\/:*?"<>|]', '_'
                        $outFile = Join-Path $ContentDir ($safeId + $ext)
                        # Across several INDX files the same id can legitimately
                        # appear twice; neither copy is overwritten.
                        if (Test-Path -LiteralPath $outFile) {
                            $k = 1
                            while (Test-Path -LiteralPath (Join-Path $ContentDir ('{0}-{1}{2}' -f $safeId, $k, $ext))) { $k++ }
                            $outFile = Join-Path $ContentDir ('{0}-{1}{2}' -f $safeId, $k, $ext)
                            $contentClashes++
                        }

                        $stream = [System.IO.File]::Create($outFile)
                        try {
                            $buf = New-Object byte[] 65536
                            $n = 0
                            while (($n = $reader.ReadElementContentAsBase64($buf, 0, $buf.Length)) -gt 0) {
                                $stream.Write($buf, 0, $n)
                                $payloadBytes += $n
                            }
                        }
                        finally { $stream.Dispose() }

                        $payloads++
                        $cur[$disp] = $outFile
                        break
                    }

                    if ($reader.IsEmptyElement) {
                        $disp = Get-DisplayName -Name $name
                        if (-not $colSet.Contains($disp)) {
                            [void]$colSet.Add($disp); $columns.Add($disp); $colFull[$disp] = $name
                        }
                        elseif ($colFull[$disp] -ne $name -and $collide.Count -lt 10) {
                            [void]$collide.Add(('{0} <- {1} and {2}' -f $disp, $colFull[$disp], $name))
                        }
                        $cur[$disp] = ''
                        $pending = $null
                    }
                    else { $pending = $name }
                    break
                }

                ([System.Xml.XmlNodeType]::Text) {
                    if ($null -ne $cur -and $null -ne $pending) {
                        $disp = Get-DisplayName -Name $pending
                        if (-not $colSet.Contains($disp)) {
                            [void]$colSet.Add($disp); $columns.Add($disp); $colFull[$disp] = $pending
                        }
                        elseif ($colFull[$disp] -ne $pending -and $collide.Count -lt 10) {
                            [void]$collide.Add(('{0} <- {1} and {2}' -f $disp, $colFull[$disp], $pending))
                        }
                        $v = $reader.Value
                        if ($v.IndexOf("`n") -ge 0 -or $v.IndexOf("`r") -ge 0) {
                            $newlineValues++
                            if     ($NewlineInValue -eq 'SPACE') { $v = $v -replace "`r`n", ' ' -replace "[`r`n]", ' ' }
                            elseif ($NewlineInValue -eq 'STRIP') { $v = $v -replace "`r`n", ''  -replace "[`r`n]", '' }
                        }
                        $cur[$disp] = $v
                        $pending = $null
                    }
                    break
                }

                ([System.Xml.XmlNodeType]::CDATA) {
                    if ($null -ne $cur -and $null -ne $pending) {
                        $disp = Get-DisplayName -Name $pending
                        if (-not $colSet.Contains($disp)) {
                            [void]$colSet.Add($disp); $columns.Add($disp); $colFull[$disp] = $pending
                        }
                        $cur[$disp] = $reader.Value
                        $pending = $null
                    }
                    break
                }

                ([System.Xml.XmlNodeType]::EndElement) {
                    if ($reader.LocalName -eq $DocElement -and $null -ne $cur) {
                        $rows.Add($cur); $cur = $null; $pending = $null
                        if ($MaxDocs -gt 0 -and $rows.Count -ge $MaxDocs) { $stop = $true }
                    }
                    else {
                        if ($null -ne $cur -and $null -ne $pending -and $reader.Name -eq $pending) {
                            $disp = Get-DisplayName -Name $pending
                            if (-not $colSet.Contains($disp)) {
                                [void]$colSet.Add($disp); $columns.Add($disp); $colFull[$disp] = $pending
                            }
                            $cur[$disp] = ''
                        }
                        $pending = $null
                    }
                    break
                }
            }
        }

        if ($null -ne $cur) { $rows.Add($cur) }
    }
    catch [System.Xml.XmlException] {
        $parseError = ("parse error at line {0} position {1}: {2}" -f `
                       $_.Exception.LineNumber, $_.Exception.LinePosition, $_.Exception.Message)
    }
    finally {
        if ($reader) { $reader.Dispose() }
        elseif ($sr) { $sr.Dispose() }
        elseif ($fs) { $fs.Dispose() }
    }

    return [pscustomobject]@{
        Ok = ($null -eq $parseError); Error = $parseError
        Rows = $rows; Columns = $columns; ColFull = $colFull; Collisions = $collide
        Payloads = $payloads; PayloadBytes = $payloadBytes
        NewlineValues = $newlineValues; EmptyDocId = $emptyDocId; ContentClashes = $contentClashes
    }
}

# ---------------------------------------------------------------------------
# Output
# ---------------------------------------------------------------------------

function Write-RowsCsv {
    param(
        [System.Collections.Generic.List[hashtable]] $Rows,
        [System.Collections.Generic.List[string]]    $Columns,
        [string]                                     $Destination,
        [System.Text.Encoding]                       $Enc
    )

    $needsQuote = [char[]]@($Separator[0], '"', "`r", "`n")
    $quoted = 0

    $out = New-Object System.IO.StreamWriter($Destination, $false, $Enc)
    try {
        $out.Write(($Columns -join $Separator)); $out.Write("`n")
        foreach ($r in $Rows) {
            $sb = New-Object System.Text.StringBuilder
            for ($k = 0; $k -lt $Columns.Count; $k++) {
                if ($k -gt 0) { [void]$sb.Append($Separator) }
                $v = if ($r.ContainsKey($Columns[$k])) { [string]$r[$Columns[$k]] } else { '' }
                if ($v -and $v.IndexOfAny($needsQuote) -ge 0) {
                    $quoted++
                    [void]$sb.Append('"').Append($v.Replace('"', '""')).Append('"')
                }
                else { [void]$sb.Append($v) }
            }
            $out.Write($sb.ToString()); $out.Write("`n")
        }
    }
    finally { $out.Dispose() }

    return $quoted
}

<#
    Reads the CSV back with a quote-aware parser and checks that every record has the
    header's field count and that the record count matches what was extracted. Those
    catch a truncated write, a stray separator and an unbalanced quote - the three
    ways this file can be wrong in a manner invisible until something downstream
    mis-parses it.
#>
function Test-CsvIntegrity {
    param([string] $Csv, [string] $Sep, [int] $ExpectedRecords, [System.Text.Encoding] $Enc)

    $sepCh = $Sep[0]
    $reader = $null
    $header = -1; $records = 0; $multiline = 0
    $bad = New-Object 'System.Collections.Generic.List[string]'

    try {
        $reader = New-Object System.IO.StreamReader($Csv, $Enc, $false, 1048576)
        $fields = 1; $inQuote = $false; $sawAny = $false; $spans = $false

        while (($ch = $reader.Read()) -ge 0) {
            $c = [char]$ch
            $sawAny = $true

            if ($inQuote) {
                if ($c -eq '"') {
                    if ([char]$reader.Peek() -eq '"') { [void]$reader.Read() }
                    else { $inQuote = $false }
                }
                elseif ($c -eq "`n") { $spans = $true }
                continue
            }

            if ($c -eq '"')    { $inQuote = $true; continue }
            if ($c -eq $sepCh) { $fields++; continue }
            if ($c -eq "`r")   { continue }

            if ($c -eq "`n") {
                if ($header -lt 0) { $header = $fields }
                else {
                    $records++
                    if ($fields -ne $header -and $bad.Count -lt 20) {
                        [void]$bad.Add(('record {0} has {1} field(s), header has {2}' -f $records, $fields, $header))
                    }
                    if ($spans) { $multiline++ }
                }
                $fields = 1; $spans = $false
            }
        }

        if ($sawAny -and $fields -gt 1) {
            if ($header -lt 0) { $header = $fields }
            else {
                $records++
                if ($fields -ne $header -and $bad.Count -lt 20) {
                    [void]$bad.Add(('record {0} has {1} field(s), header has {2}' -f $records, $fields, $header))
                }
                if ($spans) { $multiline++ }
            }
        }

        $unbalanced = $inQuote
    }
    finally { if ($reader) { $reader.Dispose() } }

    return [pscustomobject]@{
        HeaderFields = $header; Records = $records; Mismatches = $bad
        Multiline = $multiline; Unbalanced = $unbalanced
        Truncated = ($records -ne $ExpectedRecords); Expected = $ExpectedRecords
    }
}

function Write-WhereClause {
    param([string[]] $Values, [string] $Column, [string] $Destination, [int] $ChunkSize, [System.Text.Encoding] $Enc)

    $w = New-Object System.IO.StreamWriter($Destination, $false, $Enc)
    try {
        $chunks = [Math]::Ceiling($Values.Count / [double]$ChunkSize)
        # Several IN lists combined with OR, so the clause stays valid past the
        # database's limit on expressions in a single IN.
        if ($chunks -gt 1) { $w.Write("(`n") }

        for ($c = 0; $c -lt $chunks; $c++) {
            $slice = $Values[($c * $ChunkSize) .. ([Math]::Min(($c + 1) * $ChunkSize, $Values.Count) - 1)]
            if ($c -gt 0) { $w.Write("`nOR`n") }
            $w.Write($Column); $w.Write(" IN (`n")

            $line = New-Object System.Text.StringBuilder
            for ($k = 0; $k -lt $slice.Count; $k++) {
                $item = "'" + ($slice[$k].Replace("'", "''")) + "'"
                if ($k -lt $slice.Count - 1) { $item += ',' }
                if ($line.Length + $item.Length -gt 100) {
                    $w.Write($line.ToString()); $w.Write("`n"); $line.Length = 0
                }
                [void]$line.Append($item)
            }
            if ($line.Length -gt 0) { $w.Write($line.ToString()); $w.Write("`n") }
            $w.Write(")")
        }

        if ($chunks -gt 1) { $w.Write("`n)") }
        $w.Write("`n")
    }
    finally { $w.Dispose() }

    return $chunks
}

<#
    Writes one output unit: the CSV, its verification, and the optional IN clause.
    Called once per input file, or once for the merged set.
#>
function Complete-Output {
    param(
        [System.Collections.Generic.List[hashtable]] $Rows,
        [System.Collections.Generic.List[string]]    $Columns,
        [string]                                     $Csv,
        [string]                                     $Where,
        [System.Text.Encoding]                       $Enc
    )

    $quoted = Write-RowsCsv -Rows $Rows -Columns $Columns -Destination $Csv -Enc $Enc
    Log ("  csv={0}" -f $Csv)
    Log ("    rows={0:n0} columns={1} quotedValues={2}" -f $Rows.Count, $Columns.Count, $quoted)

    $bad = $false

    if ($quoted -gt 0) {
        Log ("    NOTE {0} value(s) contain the separator and were quoted" -f $quoted)
        Log  "    NOTE the legacy reader does not understand quoting, so it could not have produced these rows"
        $bad = $true
    }

    if (-not $NoVerify) {
        $v = Test-CsvIntegrity -Csv $Csv -Sep $Separator -ExpectedRecords $Rows.Count -Enc $Enc
        Log ("    verify headerFields={0} records={1} multilineRecords={2}" -f $v.HeaderFields, $v.Records, $v.Multiline)
        if ($v.Unbalanced) { Log "    ERROR unbalanced quote: the CSV is truncated or malformed"; $script:hardError = $true }
        if ($v.Truncated)  { Log ("    ERROR record count {0} does not match the {1} row(s) extracted" -f $v.Records, $v.Expected); $script:hardError = $true }
        if (@($v.Mismatches).Count -gt 0) {
            Log ("    ERROR {0} record(s) do not have the header's field count:" -f @($v.Mismatches).Count)
            foreach ($m in @($v.Mismatches)) { Log ("      {0}" -f $m) }
            $script:hardError = $true
        }
        if (-not $v.Unbalanced -and -not $v.Truncated -and @($v.Mismatches).Count -eq 0) {
            Log "    verify=OK every record has the header's field count"
        }
    }

    if ($UniqueKeyWhereCondition) {
        $keyCol = @($Columns | Where-Object {
                        $_ -eq $UniqueKeyWhereCondition -or $_ -like ('*:' + $UniqueKeyWhereCondition)
                    }) | Select-Object -First 1

        if (-not $keyCol) {
            Log ("    WARNING key element '{0}' not found; columns are: {1}" -f $UniqueKeyWhereCondition, ($Columns -join ', '))
            $bad = $true
        }
        else {
            $seenKeys = New-Object 'System.Collections.Generic.HashSet[string]'
            $ordered  = New-Object 'System.Collections.Generic.List[string]'
            $total = 0; $empty = 0
            foreach ($r in $Rows) {
                $v2 = if ($r.ContainsKey($keyCol)) { [string]$r[$keyCol] } else { '' }
                if ([string]::IsNullOrWhiteSpace($v2)) { $empty++; continue }
                $total++
                if ($seenKeys.Add($v2)) { $ordered.Add($v2) }
            }

            $sqlName = if ($WhereColumnName) { $WhereColumnName } else { $keyCol.Substring($keyCol.IndexOf(':') + 1) }

            if ($ordered.Count -gt 0) {
                $chunks = Write-WhereClause -Values $ordered.ToArray() -Column $sqlName `
                                            -Destination $Where -ChunkSize $MaxInItems -Enc $Enc
                Log ("    key={0} values={1} unique={2} empty={3} inLists={4}" -f $keyCol, $total, $ordered.Count, $empty, $chunks)
                Log ("    where={0}" -f $Where)
            }
            if ($total -ne $ordered.Count) {
                Log ("    NOTE {0} duplicate key value(s): a repeated id is itself a defect" -f ($total - $ordered.Count))
                $bad = $true
            }
            if ($empty -gt 0) { Log ("    NOTE {0} row(s) have no value for the key" -f $empty); $bad = $true }
        }
    }

    return $bad
}

# ---------------------------------------------------------------------------

$script:hardError = $false
$exitCode = 0

try {
    try { $enc = [System.Text.Encoding]::GetEncoding($Encoding) }
    catch { throw "Unknown charset '$Encoding'. Try windows-1252, ISO-8859-1, or utf-8." }

    $files = @()
    foreach ($p in $Path) {
        if (Test-Path -LiteralPath $p -PathType Container) {
            $files += @(Get-ChildItem -LiteralPath $p -File -Filter $Filter -ErrorAction SilentlyContinue)
        }
        elseif (Test-Path -LiteralPath $p -PathType Leaf) {
            $files += @(Get-Item -LiteralPath $p)
        }
        else {
            $files += @(Get-ChildItem -Path $p -File -ErrorAction SilentlyContinue)
        }
    }
    $files = @($files | Where-Object { $_.Extension -notin @('.bak', '.tmp', '.ps1', '.csv', '.txt') } |
                        Sort-Object FullName -Unique)

    if ($files.Count -eq 0) {
        Log ("WARN no file matched: {0}" -f ($Path -join ', '))
        Log  "END exit=0"
        exit 0
    }

    if ($Merge) {
        if (-not $CsvOut) { $CsvOut = '.\indx-merged.csv' }
    }
    elseif ($files.Count -gt 1 -and $CsvOut) {
        throw "-CsvOut names a single destination but $($files.Count) files matched. Add -Merge to combine them, or omit -CsvOut to write one CSV per input."
    }

    if ($ContentDir -and -not (Test-Path -LiteralPath $ContentDir)) {
        New-Item -ItemType Directory -Path $ContentDir -Force | Out-Null
    }

    Log ("START files={0} mode={1} charset={2} contentDir={3}" -f `
         $files.Count, $(if ($Merge) { 'MERGE' } else { 'per-file' }), $Encoding,
         $(if ($ContentDir) { $ContentDir } else { '(none)' }))

    # Merged accumulators. The union of the columns is kept in order of first
    # appearance, so the header mirrors the first file and grows only when a later
    # file introduces something new.
    $allRows = New-Object 'System.Collections.Generic.List[hashtable]'
    $allCols = New-Object 'System.Collections.Generic.List[string]'
    $allColSet = New-Object 'System.Collections.Generic.HashSet[string]'
    $allColFull = @{}
    $newCols = @{}

    $i = 0; $failed = 0; $warned = $false
    $totalPayloads = 0; $totalPayloadBytes = 0L; $totalNewlines = 0; $totalClashes = 0

    foreach ($f in $files) {
        $i++
        Log ("[{0}/{1}] {2}  {3:n1} MB" -f $i, $files.Count, $f.Name, ($f.Length / 1MB))

        $r = Read-IndxRows -File $f -Enc $enc

        if (-not $r.Ok) {
            Log ("    ERROR {0}" -f $r.Error)
            Log  "    repair the file before reversing it"
            $failed++
            continue
        }

        Log ("    documents={0:n0} columns={1}" -f $r.Rows.Count, $r.Columns.Count)
        if ($ContentDir) { Log ("    payloadsDecoded={0:n0} payloadBytes={1:n0}" -f $r.Payloads, $r.PayloadBytes) }
        if ($r.NewlineValues -gt 0) {
            Log ("    NOTE {0} value(s) contained a line break; policy={1}" -f $r.NewlineValues, $NewlineInValue)
            $warned = $true
        }
        if (@($r.Collisions).Count -gt 0) {
            Log ("    WARNING {0} column name collision(s) after dropping the prefix:" -f @($r.Collisions).Count)
            foreach ($c in @($r.Collisions)) { Log ("      {0}" -f $c) }
            Log  "    WARNING re-run with -KeepPrefix to keep the columns distinct"
            $warned = $true
        }
        if ($r.ContentClashes -gt 0) {
            Log ("    NOTE {0} payload name(s) already taken; written with a -N suffix" -f $r.ContentClashes)
            $warned = $true
        }

        $totalPayloads += $r.Payloads; $totalPayloadBytes += $r.PayloadBytes
        $totalNewlines += $r.NewlineValues; $totalClashes += $r.ContentClashes

        if ($Merge) {
            $before = $allCols.Count
            foreach ($c in $r.Columns) {
                if ($allColSet.Add($c)) { $allCols.Add($c); $allColFull[$c] = $r.ColFull[$c] }
            }
            if ($allCols.Count -gt $before -and $before -gt 0) {
                $added = $allCols.Count - $before
                $newCols[$f.Name] = $added
                Log ("    NOTE {0} column(s) not seen in the previous files" -f $added)
            }

            if (-not $NoSourceColumn) {
                if ($allColSet.Add($SourceColumn)) { $allCols.Add($SourceColumn); $allColFull[$SourceColumn] = $SourceColumn }
                foreach ($row in $r.Rows) { $row[$SourceColumn] = $f.Name }
            }

            foreach ($row in $r.Rows) { $allRows.Add($row) }
        }
        else {
            $csv = if ($CsvOut) { $CsvOut } else { $f.FullName + '.csv' }
            $whr = if ($WhereOut) { $WhereOut } else { $csv + '.where.txt' }
            if (Complete-Output -Rows $r.Rows -Columns $r.Columns -Csv $csv -Where $whr -Enc $enc) { $warned = $true }
        }
    }

    if ($Merge) {
        if ($allRows.Count -eq 0) {
            Log "WARN nothing to merge: no file produced any row"
        }
        else {
            $whr = if ($WhereOut) { $WhereOut } else { $CsvOut + '.where.txt' }
            Log "MERGED OUTPUT"
            Log ("  filesContributing={0}" -f ($files.Count - $failed))
            if ($newCols.Count -gt 0) {
                Log "  NOTE the column set is not identical across files:"
                foreach ($e in $newCols.GetEnumerator()) { Log ("    {0} added {1} column(s)" -f $e.Key, $e.Value) }
                Log  "  NOTE rows from a file lacking a column leave it empty, which is not the same as an empty value"
                $warned = $true
            }
            if (Complete-Output -Rows $allRows -Columns $allCols -Csv $CsvOut -Where $whr -Enc $enc) { $warned = $true }
        }
    }

    if ($PropertiesOut) {
        $cols = if ($Merge) { $allCols } else { $null }
        if ($null -eq $cols -or $cols.Count -eq 0) {
            # Per-file mode: the last successfully parsed file defines the mapping.
            $cols = $allCols
        }
        if ($cols -and $cols.Count -gt 0) {
            $p = New-Object System.IO.StreamWriter($PropertiesOut, $false, $enc)
            try {
                $p.Write("# Generated by Export-ElarIndxCsv`n")
                $p.Write("# Identity mapping: the CSV column name equals the element it fills.`n`n")
                $idCol = @($cols | Where-Object { $_ -like ('*:' + $DocIdTag) -or $_ -eq $DocIdTag }) | Select-Object -First 1
                if (-not $idCol) { $idCol = $cols[0] }
                $p.Write(("{0}.input.doc_id_reference={1}`n" -f $FamilyType, $idCol))
                foreach ($c in $cols) {
                    if (-not $NoSourceColumn -and $c -eq $SourceColumn) { continue }
                    $full = if ($allColFull.ContainsKey($c)) { $allColFull[$c] } else { $c }
                    $p.Write(("{0}.tagNameMapping.{1}={2}`n" -f $FamilyType, $c, $full))
                }
            }
            finally { $p.Dispose() }
            Log ("  properties={0}" -f $PropertiesOut)
        }
        else {
            Log "  WARNING -PropertiesOut needs -Merge to know the full column set; nothing written"
            $warned = $true
        }
    }

    Log "SUMMARY"
    Log ("  filesScanned={0}" -f $files.Count)
    Log ("  filesFailed={0}" -f $failed)
    if ($Merge) { Log ("  mergedRows={0:n0} mergedColumns={1}" -f $allRows.Count, $allCols.Count) }
    if ($ContentDir) {
        Log ("  payloadsDecoded={0:n0}" -f $totalPayloads)
        Log ("  payloadBytes={0:n0}" -f $totalPayloadBytes)
        if ($totalClashes -gt 0) { Log ("  payloadNameClashes={0:n0}" -f $totalClashes) }
    }
    if ($totalNewlines -gt 0) { Log ("  valuesWithLineBreak={0:n0}" -f $totalNewlines) }

    if ($failed -gt 0 -or $script:hardError) { $exitCode = 1 }
    elseif ($warned) { $exitCode = 2 }

    Log ("END exit={0}" -f $exitCode)
}
catch {
    Log ("ERROR {0}" -f $_.Exception.Message)
    Log  "END exit=1"
    exit 1
}

exit $exitCode
