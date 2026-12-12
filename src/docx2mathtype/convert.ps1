# convert.ps1 - turn LaTeX text formulas in a Word document into MathType objects.
#
# Input : an existing .docx containing LaTeX text formulas:
#           $...$      inline
#           $$...$$    display
#           \[...\]    display
#         (Word equations can be rewritten to LaTeX text first by omml2tex.py.)
# Output: a new .docx where every formula is a real MathType object
#         (Equation.DSMT4).  Original numbering text is kept by default;
#         -RenumberChapter N rebuilds chapter-based number fields.
#
# Formulas inside table cells are skipped by default.  -IncludeTables is
# experimental: MathType's TeX toggle may raise "数值超出范围" inside cells.
# For table-cell formulas use the offline path (docx2mt-offline) instead.
# Word is single-instance: close all Word windows before running.

param(
    [Parameter(Mandatory = $true)][string]$InputPath,
    [Parameter(Mandatory = $true)][string]$OutputPath,
    [int]$RenumberChapter = 0,
    [switch]$StripNumbering,
    [int]$ChunkSize = 50,
    [switch]$Resume,
    [switch]$IncludeTables,
    [switch]$SkipCjk,
    [switch]$UpdateFields,
    [string]$ProgressPath = ""
)

$ErrorActionPreference = 'Stop'
$startedAt = Get-Date
$ChunkSize = [Math]::Max(1, $ChunkSize)
$word = $null
$doc = $null
$nConv = 0
$nFail = 0
$nSkipTable = 0
$nSkipCjk = 0
$nRenumber = 0
$nStrip = 0
$warnings = [System.Collections.Generic.List[string]]::new()
$InputPath = [System.IO.Path]::GetFullPath([System.IO.Path]::Combine((Get-Location).Path, $InputPath))
$OutputPath = [System.IO.Path]::GetFullPath([System.IO.Path]::Combine((Get-Location).Path, $OutputPath))
$outDir = [System.IO.Path]::GetDirectoryName($OutputPath)
if ($outDir -and -not (Test-Path -LiteralPath $outDir)) {
    New-Item -ItemType Directory -Path $outDir -Force | Out-Null
}
$progressBase = if ($ProgressPath) {
    [System.IO.Path]::GetFullPath([System.IO.Path]::Combine((Get-Location).Path, $ProgressPath))
} else {
    $OutputPath + '.progress'
}
$progressDoc = $progressBase + '.docx'
$progressJson = $progressBase + '.json'
$totalParas = 0
$nextIndex = 0
$pi = 0
$resumed = [bool]$Resume
$errors = [System.Collections.Generic.List[string]]::new()

function Write-Result([bool]$ok, [string]$message) {
    $payload = [ordered]@{
        ok               = $ok
        action           = 'convert'
        input            = $InputPath
        output           = $OutputPath
        converted        = $nConv
        failed           = $nFail
        skipped_in_table = $nSkipTable
        skipped_cjk      = $nSkipCjk
        renumbered       = $nRenumber
        stripped         = $nStrip
        renumber_chapter = $RenumberChapter
        resumed          = $resumed
        chunk_size       = $ChunkSize
        include_tables   = [bool]$IncludeTables
        message          = $message
        warnings         = @($warnings)
        errors           = @($errors)
    }
    Write-Output ($payload | ConvertTo-Json -Depth 3 -Compress)
}

function Find-DollarIn([int]$from, [int]$to) {
    if ($from -ge $to) { return -1 }
    $rng = $doc.Range($from, $to)
    $find = $rng.Find
    $find.ClearFormatting()
    $find.Text = '$'
    $find.MatchWildcards = $false
    $find.Forward = $true
    $find.Wrap = 0
    if ($find.Execute()) { return $rng.Start }
    return -1
}

function Find-TextIn([string]$needle, [int]$from, [int]$to) {
    if ($from -ge $to) { return -1 }
    $rng = $doc.Range($from, $to)
    $find = $rng.Find
    $find.ClearFormatting()
    $find.Text = $needle
    $find.MatchWildcards = $false
    $find.Forward = $true
    $find.Wrap = 0
    if ($find.Execute()) { return $rng.Start }
    return -1
}

function Test-EscapedDollar([int]$pos, [int]$paraStart) {
    if ($pos -le $paraStart) { return $false }
    return ($doc.Range($pos - 1, $pos).Text -eq '\')
}

function Test-LikelyCurrency([string]$tex) {
    if ([string]::IsNullOrEmpty($tex)) { return $true }
    if ($tex -match '^\s|\s$') { return $true }
    if ($tex -match '^\d+(?:\.\d+)?\s+[^=+\-*/^_{}()<>\\]') { return $true }
    return $false
}

function Test-IsMathTypeShape([object]$shape) {
    try {
        if ($shape.Type -ne 1) { return $false }  # wdInlineShapeEmbeddedOLEObject = 1
        $progId = $shape.OLEFormat.ProgID
        return ($null -ne $progId -and $progId -like 'Equation.DSMT*')
    }
    catch {
        return $false
    }
}

function Get-MathTypeShapeCount([object]$range) {
    $cnt = 0
    try {
        foreach ($sh in $range.InlineShapes) {
            if (Test-IsMathTypeShape $sh) { $cnt += 1 }
        }
    }
    catch {}
    return $cnt
}

$script:CodeStyleNames = @(
    'code', 'sourcecode', 'source code', 'codeblock', 'code block',
    'verbatim', 'htmlpreformatted', 'html preformatted', 'listing',
    ([string]([char]0x4EE3) + [char]0x7801 + [char]0x5757),
    ([string]([char]0x4EE3) + [char]0x7801)
)

function Test-IsCodeParagraph([object]$para) {
    try {
        $st = $para.Style
        if ($null -eq $st) { return $false }
        $name = ([string]$st.NameLocal).Trim().ToLowerInvariant()
        return ($script:CodeStyleNames -contains $name)
    }
    catch {
        return $false
    }
}

function Strip-TrailingNumberAndCheckDisplay([object]$para) {
    $mtCount = Get-MathTypeShapeCount $para.Range
    $totalShapes = 0
    try { $totalShapes = $para.Range.InlineShapes.Count } catch {}
    $raw = $para.Range.Text
    $m = [regex]::Match($raw, '\s*[(\[\uFF08]\s*(?:\d+|[A-Z])(?:[.-]\d+)?\s*[)\]\uFF09]\s*$')
    $withoutNum = if ($m.Success) { $raw.Substring(0, $m.Index) } else { $raw }
    $plain = $withoutNum -replace "`t", "" -replace "`r", "" -replace [char]1, "" -replace [char]2, ""
    return [ordered]@{
        is_display_only = ($mtCount -ge 1 -and $totalShapes -eq $mtCount -and $plain.Trim() -eq "")
        match           = $m
    }
}

function Convert-Paragraph([int]$pi) {
    $para = $doc.Paragraphs.Item($pi)
    if (Test-IsCodeParagraph $para) {
        return
    }
    if (-not $IncludeTables -and $para.Range.Tables.Count -gt 0) {
        $script:nSkipTable += 1
        return
    }
    $pStart = $para.Range.Start
    $pEnd = $para.Range.End

    # display formulas written as \[ ... \]
    $searchFrom = $pStart
    $guardB = 0
    while ($true) {
        $q1 = Find-TextIn '\[' $searchFrom $pEnd
        if ($q1 -lt 0) { break }
        $q2 = Find-TextIn '\]' ($q1 + 2) $pEnd
        if ($q2 -lt 0) { break }
        $texB = $doc.Range($q1 + 2, $q2).Text
        if ($SkipCjk -and $texB -match '[\u4e00-\u9fa5]') {
            $script:nSkipCjk += 1
            $searchFrom = $q2 + 2
            continue
        }
        $lenB = ($q2 + 2) - $q1
        $rngB = $doc.Range($q1, $q1 + $lenB)
        $beforeB = $doc.InlineShapes.Count
        $rngB.Select()
        try { $null = $word.Run('MTCommand_TeXToggle') } catch {}
        if ($doc.InlineShapes.Count -eq ($beforeB + 1)) {
            $script:nConv += 1
        }
        else {
            $script:nFail += 1
            $errors.Add("object count mismatch (display \\[...\\])")
            $searchFrom = $q1 + 2
            $guardB += 1
            if ($guardB -gt 200) { break }
            continue
        }
        $para = $doc.Paragraphs.Item($pi)
        $pStart = $para.Range.Start
        $pEnd = $para.Range.End
        $searchFrom = $pStart
        $guardB += 1
        if ($guardB -gt 200) { break }
    }

    # inline formulas written as \( ... \)
    $pStart = $para.Range.Start
    $pEnd = $para.Range.End
    $searchFrom = $pStart
    $guardP = 0
    while ($true) {
        $q1 = Find-TextIn '\(' $searchFrom $pEnd
        if ($q1 -lt 0) { break }
        $q2 = Find-TextIn '\)' ($q1 + 2) $pEnd
        if ($q2 -lt 0) { break }
        $texP = $doc.Range($q1 + 2, $q2).Text.Trim()
        if ([string]::IsNullOrEmpty($texP)) {
            $searchFrom = $q2 + 2
            continue
        }
        if ($SkipCjk -and $texP -match '[\u4e00-\u9fa5]') {
            $script:nSkipCjk += 1
            $searchFrom = $q2 + 2
            continue
        }
        $lenP = ($q2 + 2) - $q1
        $replP = '$' + $texP + '$'
        $rngP = $doc.Range($q1, $q1 + $lenP)
        $beforeP = $doc.InlineShapes.Count
        $rngP.Text = $replP
        $rngP.SetRange($q1, $q1 + $replP.Length)
        $rngP.Select()
        try { $null = $word.Run('MTCommand_TeXToggle') } catch {}
        if ($doc.InlineShapes.Count -eq ($beforeP + 1)) {
            $script:nConv += 1
        }
        else {
            $replP2 = '\[' + $texP + '\]'
            $rngP2 = $doc.Range($q1, $q1 + $replP.Length)
            $rngP2.Text = $replP2
            $rngP2.SetRange($q1, $q1 + $replP2.Length)
            $rngP2.Select()
            try { $null = $word.Run('MTCommand_TeXToggle') } catch {}
            if ($doc.InlineShapes.Count -eq ($beforeP + 1)) {
                $script:nConv += 1
            }
            else {
                $script:nFail += 1
                $errors.Add("object count mismatch (inline \\(...\\))")
                $searchFrom = $q1 + 2
                $guardP += 1
                if ($guardP -gt 200) { break }
                continue
            }
        }
        $para = $doc.Paragraphs.Item($pi)
        $pStart = $para.Range.Start
        $pEnd = $para.Range.End
        $searchFrom = $pStart
        $guardP += 1
        if ($guardP -gt 200) { break }
    }

    $pStart = $para.Range.Start
    $searchFrom = $pStart
    $guard = 0
    while ($true) {
        $p1 = Find-DollarIn $searchFrom $pEnd
        if ($p1 -lt 0) { break }
        if (Test-EscapedDollar $p1 $pStart) {
            $searchFrom = $p1 + 1
            continue
        }
        $p2 = Find-DollarIn ($p1 + 1) $pEnd
        if ($p2 -lt 0) { break }
        while ($p2 -ge 0 -and (Test-EscapedDollar $p2 $pStart)) {
            $p2 = Find-DollarIn ($p2 + 1) $pEnd
        }
        if ($p2 -lt 0) { break }

        $display = ($p2 -eq ($p1 + 1))
        if ($display) {
            $p3 = Find-DollarIn ($p2 + 1) $pEnd
            while ($p3 -ge 0 -and (Test-EscapedDollar $p3 $pStart)) {
                $p3 = Find-DollarIn ($p3 + 1) $pEnd
            }
            if ($p3 -lt 0) { break }
            $p4 = Find-DollarIn ($p3 + 1) $pEnd
            if ($p4 -ne ($p3 + 1)) { $searchFrom = $p1 + 1; continue }
            $tex = $doc.Range($p1 + 2, $p3).Text
            if ($SkipCjk -and $tex -match '[\u4e00-\u9fa5]') {
                $script:nSkipCjk += 1
                $searchFrom = $p4 + 1
                continue
            }
            $len = ($p4 + 1) - $p1
            $repl = '\[' + $tex + '\]'
        }
        else {
            $tex = $doc.Range($p1 + 1, $p2).Text
            if (Test-LikelyCurrency $tex) {
                $searchFrom = $p1 + 1
                continue
            }
            if ($SkipCjk -and $tex -match '[\u4e00-\u9fa5]') {
                $script:nSkipCjk += 1
                $searchFrom = $p2 + 1
                continue
            }
            $len = ($p2 + 1) - $p1
            $repl = '$' + $tex + '$'
        }

        $rng = $doc.Range($p1, $p1 + $len)
        $before = $doc.InlineShapes.Count
        $rng.Text = $repl
        $rng.SetRange($p1, $p1 + $repl.Length)
        $rng.Select()
        try {
            $null = $word.Run('MTCommand_TeXToggle')
        }
        catch {
            $errors.Add("toggle failed: $($_.Exception.Message)")
            $script:nFail += 1
            $searchFrom = $p1 + 1
            continue
        }
        if ($doc.InlineShapes.Count -eq ($before + 1)) {
            $script:nConv += 1
        }
        else {
            $convertedRetry = $false
            if (-not $display) {
                # Retry inline wrapped in braces (${tex}$): fixes MathType refusing pure plain-ASCII identifiers like $ij$ or $RPVS$
                $replBrace = '${' + $tex + '}$'
                $rngBrace = $doc.Range($p1, $p1 + $repl.Length)
                $rngBrace.Text = $replBrace
                $rngBrace.SetRange($p1, $p1 + $replBrace.Length)
                $rngBrace.Select()
                try { $null = $word.Run('MTCommand_TeXToggle') } catch {}
                if ($doc.InlineShapes.Count -eq ($before + 1)) {
                    $script:nConv += 1
                    $convertedRetry = $true
                }
                else {
                    $repl = $replBrace
                }
            }
            if (-not $convertedRetry) {
                # Retry once as a display equation
                $repl2 = '\[' + $tex + '\]'
                $rng2 = $doc.Range($p1, $p1 + $repl.Length)
                $rng2.Text = $repl2
                $rng2.SetRange($p1, $p1 + $repl2.Length)
                $rng2.Select()
                try { $null = $word.Run('MTCommand_TeXToggle') } catch {}
                if ($doc.InlineShapes.Count -eq ($before + 1)) {
                    $script:nConv += 1
                    $convertedRetry = $true
                }
                else {
                    # Restore original delimiter so failed formulas keep clean source text
                    $origRepl = if ($display) { '$$' + $tex + '$$' } else { '$' + $tex + '$' }
                    try {
                        $rngRest = $doc.Range($p1, $p1 + $repl2.Length)
                        $rngRest.Text = $origRepl
                    } catch {}
                    $snippet = if ($tex.Length -gt 60) { $tex.Substring(0, 60) } else { $tex }
                    $errors.Add("object count mismatch; tex=$snippet")
                    $script:nFail += 1
                    $searchFrom = $p1 + 1
                    continue
                }
            }
        }
        # the paragraph shrank: refresh its bounds and scan again from the top
        $para = $doc.Paragraphs.Item($pi)
        $pStart = $para.Range.Start
        $searchFrom = $pStart
        $pEnd = $para.Range.End
        $guard += 1
        if ($guard -gt 200) { break }
    }
}

try {
    for ($wait = 0; $wait -lt 12; $wait++) {
        $running = @(Get-Process WINWORD -ErrorAction SilentlyContinue)
        if ($running.Count -eq 0) { break }
        $visible = @($running | Where-Object { -not [string]::IsNullOrWhiteSpace($_.MainWindowTitle) })
        if ($visible.Count -gt 0 -or $wait -eq 11) {
            throw "Microsoft Word is running (PID $($running.Id -join ',')). Close all Word windows first."
        }
        Start-Sleep -Milliseconds 500
    }
    if (-not (Test-Path -LiteralPath $InputPath)) { throw "input not found: $InputPath" }

    $word = New-Object -ComObject Word.Application
    $word.Visible = $false
    $word.DisplayAlerts = 0

    if ($UpdateFields) {
        $samePath = [string]::Equals($InputPath, $OutputPath, [System.StringComparison]::OrdinalIgnoreCase)
        $doc = $word.Documents.Open($InputPath, $false, (-not $samePath))
        $nFields = 0
        # Update only non-EMBED fields (skip wdFieldEmbed = 58 so MathType OLE objects are never disturbed)
        foreach ($sr in $doc.StoryRanges) {
            $cur = $sr
            while ($null -ne $cur) {
                try {
                    foreach ($fld in $cur.Fields) {
                        if ([int]$fld.Type -ne 58) {
                            try {
                                $null = $fld.Update()
                                $nFields += 1
                            } catch {}
                        }
                    }
                } catch {}
                $cur = $cur.NextStoryRange
            }
        }
        if ($samePath) {
            $doc.Save()
        } else {
            $doc.SaveAs2($OutputPath, 16)
        }
        $doc.Close(0)
        $doc = $null
        $payload = [ordered]@{
            ok             = $true
            action         = 'update_fields'
            input          = $InputPath
            output         = $OutputPath
            fields_updated = $nFields
            message        = 'done'
            warnings       = @($warnings)
            errors         = @($errors)
        }
        Write-Output ($payload | ConvertTo-Json -Depth 3 -Compress)
        exit 0
    }

    if ($Resume) {
        if (-not (Test-Path -LiteralPath $progressDoc) -or -not (Test-Path -LiteralPath $progressJson)) {
            throw "resume files not found: $progressDoc / $progressJson"
        }
        $doc = $word.Documents.Open($progressDoc, $false, $false)
        $state = Get-Content -LiteralPath $progressJson -Raw -Encoding UTF8 | ConvertFrom-Json
        $totalParas = [int]$state.total
        $nextIndex = [int]$state.next_index
        if ($nextIndex -lt 1) { $nextIndex = 0 }
    }
    else {
        $doc = $word.Documents.Open($InputPath, $false, $true)   # read-only
        $totalParas = $doc.Paragraphs.Count
        $nextIndex = $totalParas
        Remove-Item -LiteralPath $progressDoc, $progressJson -Force -ErrorAction SilentlyContinue
    }

    # 0) warn about Chinese inside \text{} before conversion (MathType may
    #    mis-encode CJK); scanning must happen while the LaTeX text still exists
    $plainAll = $doc.Content.Text
    $cjkText = [regex]::Matches($plainAll, '\\text\{[^}]*[\u4e00-\u9fa5][^}]*\}')
    if ($cjkText.Count -gt 0) {
        $samples = @()
        foreach ($w in $cjkText) { $samples += $w.Value }
        $warnings.Add("CJK inside \\text{} (check manually): " + (($samples | Select-Object -First 3) -join '; '))
    }

    # 1) LaTeX text formulas -> MathType (paragraph by paragraph, resumable)
    for ($pi = $nextIndex; $pi -ge 1; $pi--) {
        Convert-Paragraph $pi
        if ((($totalParas - $pi) + 1) % $ChunkSize -eq 0 -and $pi -gt 1) {
            $doc.SaveAs2($progressDoc, 16)
            @{ next_index = $pi - 1; total = $totalParas } | ConvertTo-Json |
                Set-Content -LiteralPath $progressJson -Encoding UTF8
            Write-Host "progress snapshot: $($totalParas - $pi + 1)/$totalParas paragraphs"
        }
        if (($totalParas - $pi) % 50 -eq 0 -and $pi -lt $totalParas) {
            Write-Host "progress: $($totalParas - $pi)/$totalParas paragraphs, converted=$script:nConv"
        }
    }

    # 2) optional numbering handling
    if ($StripNumbering -and $RenumberChapter -eq 0) {
        # 2a) drop orphan number paragraphs left by display-equation conversion
        for ($pi = $doc.Paragraphs.Count; $pi -ge 2; $pi--) {
            $para = $doc.Paragraphs.Item($pi)
            $prev = $doc.Paragraphs.Item($pi - 1)
            $t = $para.Range.Text.Trim()
            if ((Get-MathTypeShapeCount $prev.Range) -ge 1 -and $t -match '^[.\u00B7]?\s*[(\[\uFF08]?\s*(?:\d+|[A-Z])(?:[.-]\d+)?\s*[)\]\uFF09]?$') {
                $para.Range.Delete() | Out-Null
                $nStrip += 1
            }
        }
        # 2b) drop trailing text numbers inside display-equation paragraphs
        for ($pi = $doc.Paragraphs.Count; $pi -ge 1; $pi--) {
            $para = $doc.Paragraphs.Item($pi)
            if ((Get-MathTypeShapeCount $para.Range) -lt 1) { continue }
            $info = Strip-TrailingNumberAndCheckDisplay $para
            if (-not $info.is_display_only) { continue }
            $m = $info.match
            if ($m.Success) {
                $s = $para.Range.Start + $m.Index
                $e = [Math]::Min($para.Range.End - 1, $s + $m.Length)
                if ($e -gt $s -and $s -ge $para.Range.Start) {
                    $doc.Range($s, $e).Delete() | Out-Null
                    $nStrip += 1
                }
            }
        }
    }

    if ($RenumberChapter -gt 0) {
        # 2a) drop orphan number paragraphs produced by display conversion
        for ($pi = $doc.Paragraphs.Count; $pi -ge 2; $pi--) {
            $para = $doc.Paragraphs.Item($pi)
            $prev = $doc.Paragraphs.Item($pi - 1)
            $t = $para.Range.Text.Trim()
            if ((Get-MathTypeShapeCount $prev.Range) -ge 1 -and $t -match '^[.\u00B7]?\s*[(\[\uFF08]?\s*(?:\d+|[A-Z])(?:[.-]\d+)?\s*[)\]\uFF09]?$') {
                $para.Range.Delete() | Out-Null
            }
        }
        # 2b) add a fresh MathType number field to display-equation paragraphs
        for ($pi = $doc.Paragraphs.Count; $pi -ge 1; $pi--) {
            $para = $doc.Paragraphs.Item($pi)
            if ((Get-MathTypeShapeCount $para.Range) -lt 1) { continue }
            $info = Strip-TrailingNumberAndCheckDisplay $para
            if (-not $info.is_display_only) { continue }   # inline equations & images keep no number
            $m = $info.match
            if ($m.Success) {
                $s = $para.Range.Start + $m.Index
                $e = [Math]::Min($para.Range.End - 1, $s + $m.Length)
                if ($e -gt $s -and $s -ge $para.Range.Start) {
                    $doc.Range($s, $e).Delete() | Out-Null
                }
            }
            $sel = $word.Selection
            $end = $para.Range.End
            $sel.SetRange($end - 1, $end - 1)
            $sel.TypeText("`t")
            $null = $word.Run('MTCommand_InsertEqnNum')
            $nRenumber += 1
        }
    }

    # 3) save as a new document and clear progress files
    $doc.SaveAs2($OutputPath, 16)
    Remove-Item -LiteralPath $progressDoc, $progressJson -Force -ErrorAction SilentlyContinue
    $doc.Close(0)
    $doc = $null
    Write-Result $true 'done'
    exit 0
}
catch {
    $errors.Add($_.Exception.Message)
    try {
        if ($null -ne $doc -and $pi -ge 1) {
            $doc.SaveAs2($progressDoc, 16)
            @{ next_index = [Math]::Max(1, $pi); total = $totalParas } | ConvertTo-Json |
                Set-Content -LiteralPath $progressJson -Encoding UTF8
            $errors.Add("progress saved; rerun with -Resume to continue")
        }
    } catch {}
    try { if ($null -ne $doc) { $doc.Close(0) } } catch {}
    Write-Result $false $_.Exception.Message
    exit 1
}
finally {
    try { if ($null -ne $word) { $word.Quit() } } catch {}
    try { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($word) | Out-Null } catch {}
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
    Start-Sleep -Seconds 1
    for ($wTry = 0; $wTry -lt 12; $wTry++) {
        $spawned = @(Get-Process WINWORD -ErrorAction SilentlyContinue |
            Where-Object { $_.StartTime -ge $startedAt.AddSeconds(-2) })
        if ($spawned.Count -eq 0) { break }
        if ($wTry -ge 2) {
            $spawned | Stop-Process -Force -ErrorAction SilentlyContinue
        }
        Start-Sleep -Milliseconds 500
    }
}
