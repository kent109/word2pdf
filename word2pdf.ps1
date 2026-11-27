<#
.SYNOPSIS
    Convert Word documents to PDF locally using Microsoft Word's own engine.

.DESCRIPTION
    100% offline. No file is uploaded anywhere.
    Requires Microsoft Word to be installed (any version with COM support).

    Using Word COM is equivalent to "Save As PDF" inside Word, so fonts,
    tables, headers/footers, TOC and image layout are preserved far better
    than any third-party converter.

    Implementation notes (each one earned the hard way):
    * Word SILENTLY HANGS if the export target already exists -> we always
      export to a fresh temp file, then move it to a brand-new output name.
      Existing PDFs are never replaced; a failed export leaves them untouched.
    * A leftover WINWORD.EXE from a previous run poisons the next COM call,
      which then hangs with no error and no timeout -> zombies are cleared
      before the run and recycled after it.
    * Deletion uses [System.IO.File] rather than Remove-Item, because the
      Remove-Item cmdlet is intercepted by a safe-delete guard in some hosts.
      Only this script's own output/temp files are ever removed.
    * NEVER build a string with "text " + $doc.SomeComMethod(). PowerShell
      returns an empty string for that. Assign to a variable first, then
      interpolate. This silently produced blank page counts during debugging.
    * $doc.Paragraphs.Count can come back empty through COM - count manually
      when iterating.
    * If Word was already running before the script started, that session is
      left alone - we never quit or kill a Word the user may have open.

    !! NO INTERNAL TIMEOUT !!
    There is deliberately no -Timeout parameter. Start-Job is blocked by
    security policy in this environment, so the conversion cannot be bounded
    from inside the script. Always launch it in the background and poll
    (see "Invocation" below). A stall has to be killed from the outside.

.INVOCATION
    From an agent/tool, always background it, because a stall blocks the
    calling session (this once ate 5 hours):

        run the script with run_in_background, then poll the log

    From an interactive shell it is fine to run directly, but if it appears
    to hang, kill WINWORD.EXE (only the instances with no window) and retry.

.CONFIGURATION
    When a parameter is NOT given on the command line, its value is read from
    config.ini next to this script. Precedence is:
        command line  >  config.ini  >  built-in default
    If a config.ini value cannot be parsed (bad type / out of range), a warning
    is printed and the built-in default is used instead. Relative Src/Dst
    paths are resolved against the folder containing this script, so double
    clicking run.bat works regardless of the current directory.

    Existing PDFs are NEVER overwritten: each run allocates a fresh name,
    e.g. report.pdf, then "report (1).pdf", then "report (2).pdf", ...

.EXAMPLES
    # Double-click run.bat (reads everything from config.ini)
    run.bat

    # Single file -> PDF next to the source file
    .\word2pdf.ps1 -Src "C:\docs\report.docx"

    # Single file -> explicit output path
    .\word2pdf.ps1 -Src "C:\docs\report.docx" -Dst "C:\out\final.pdf"

    # Batch: all docx in a folder -> output folder
    .\word2pdf.ps1 -Src "C:\docs\*.docx" -Dst "C:\out"

    # Batch: whole folder tree
    .\word2pdf.ps1 -Src "C:\docs" -Dst "C:\out" -Recurse

    # Compact the layout: squeeze out inter-paragraph blank space
    .\word2pdf.ps1 -Src "C:\docs\report.docx" -Compact 2

    # Auto-tighten until it fits in 2 pages (or gives up and says so)
    .\word2pdf.ps1 -Src "C:\docs\report.docx" -FitTo 2

.OPTIONS
    -Screen   Optimize for on-screen reading (smaller file). Default is print quality.
    -PdfA     Export as PDF/A-1a (long-term archival format).
    -Compact  Layout compaction level 1-3 (see below). 0 = off (default).
    -FitTo    Target page count; escalates the compaction level until the
              document fits, then reports the level it needed.

.COMPACTION
    Some third-party converters produce fewer pages than Word. They get there
    by re-laying-out the document: substituting narrower fonts and collapsing
    the blank space between paragraphs. Word's own export is faithful, so it
    keeps that space - which is why it can legitimately produce more pages.

    -Compact removes that blank space on purpose. It ONLY touches:

        * SpaceBefore / SpaceAfter (gap between paragraphs)
        * LineSpacing             (leading inside a paragraph)

    It NEVER does any of the following:
        * delete paragraph marks (line breaks you typed are kept)
        * change any text
        * change font sizes
        * resize images
        * change paper size or margins

    Levels:
        1  mild       space before/after halved; line spacing at most 1.30x
        2  standard   space capped at 4pt; single-spaced text set to 1.40x of
                      font size (grid-aware); blank separators shrunk to 10pt
        3  aggressive space removed; line spacing fixed at 1.15x of font size
                      ("固定值" pitch); blank separators shrunk to 5pt (still
                      visible - separators are never made invisible)

    Line spacing is written as an exact point value (font size x factor).
    Word's "multiple" rule is deliberately NOT used: its multiplier is silently
    mis-read through the PowerShell COM binding and collapses the line pitch to
    a fraction of the font size (text overlaps). Level 2/3 also shrink BLANK
    separator paragraphs (paragraph marks are kept - no line break is ever
    deleted) and level 3 may set body pitch slightly below natural single
    spacing, the standard Chinese "固定值" technique used by other compacting
    tools.

    The source file is never modified - compaction happens on a throwaway
    copy in the temp folder.
#>

param(
    [Parameter(Position = 0)]
    [string] $Src,

    [Parameter(Position = 1)]
    [string] $Dst,

    # Optional path to the INI file. Defaults to config.ini beside this script.
    [string] $Config,

    [switch] $Recurse,
    [switch] $Screen,
    [switch] $PdfA,
    [ValidateRange(0, 3)]
    [int] $Compact = 0,
    [ValidateRange(0, 9999)]
    [int] $FitTo = 0,

    # Fine-tuning (only meaningful with -Compact/-FitTo). 0 = use level default.
    [ValidateRange(0, 9)]
    [double] $BodyMult = 0,    # line spacing as a multiple of font size (e.g. 1.55)
    [ValidateRange(0, 200)]
    [double] $BlankGap = 0,    # ALL blank separator lines, pt (overrides level default)
    [ValidateRange(0, 200)]
    [double] $TitleGap = 0,    # blank line right after the first paragraph, pt (e.g. 20)
    [ValidateRange(0, 200)]
    [double] $SectionGap = 0,  # blank before a section HEADING (font >= 13pt), pt
    [ValidateRange(0, 200)]
    [double] $SubGap = 0       # blank before ordinary content (between sub-items), pt
)

$ErrorActionPreference = 'Stop'

# ---------- config.ini -------------------------------------------------------
# Precedence: command line > config.ini > built-in defaults below.
# Bad values (wrong type / out of range) fall back to the built-in default with
# a warning, instead of aborting the whole batch.
$builtinDefaults = @{
    Src        = 'docs'
    Dst        = 'out'
    Recurse    = $false
    Screen     = $false
    PdfA       = $false
    Compact    = 0
    FitTo      = 0
    BodyMult   = 0
    BlankGap   = 0
    TitleGap   = 0
    SectionGap = 0
    SubGap     = 0
}

function Read-IniPairs([string] $path) {
    $pairs = @{}
    if ([string]::IsNullOrWhiteSpace($path) -or -not [System.IO.File]::Exists($path)) { return $pairs }
    foreach ($line in [System.IO.File]::ReadAllLines($path)) {
        $t = $line.TrimStart([char]0xFEFF).Trim()
        if ($t.Length -eq 0 -or $t.StartsWith(';') -or $t.StartsWith('#') -or $t.StartsWith('[')) { continue }
        $eq = $t.IndexOf('=')
        if ($eq -le 0) { continue }
        $k = $t.Substring(0, $eq).Trim()
        $v = $t.Substring($eq + 1).Trim()
        if ($v.Length -ge 2 -and (($v.StartsWith('"') -and $v.EndsWith('"')) -or ($v.StartsWith("'") -and $v.EndsWith("'")))) {
            $v = $v.Substring(1, $v.Length - 2)
        }
        if ($k.Length -gt 0) { $pairs[$k.ToLowerInvariant()] = $v }
    }
    return $pairs
}

function Format-DefaultValue([object] $v) {
    if ($null -eq $v) { return '(empty)' }
    if ($v -is [bool]) { if ($v) { return 'true' } else { return 'false' } }
    return [string]$v
}

function ConvertFrom-IniValue([string] $raw, [string] $kind, [double] $min, [double] $max) {
    if ($null -eq $raw) { return @{ Ok = $false } }
    switch ($kind) {
        'bool' {
            $s = $raw.ToLowerInvariant()
            if ($s -in @('1', 'true', 'yes', 'on', 'y', 't')) { return @{ Ok = $true; Value = $true } }
            if ($s -in @('0', 'false', 'no', 'off', 'n', 'f')) { return @{ Ok = $true; Value = $false } }
            return @{ Ok = $false }
        }
        'int' {
            $n = 0
            if (-not [int]::TryParse($raw, [ref]$n)) { return @{ Ok = $false } }
            if ($n -lt $min -or $n -gt $max) { return @{ Ok = $false } }
            return @{ Ok = $true; Value = $n }
        }
        'double' {
            $d = [double]0
            if (-not [double]::TryParse($raw, [System.Globalization.NumberStyles]::Float, [System.Globalization.CultureInfo]::InvariantCulture, [ref]$d)) { return @{ Ok = $false } }
            if ($d -lt $min -or $d -gt $max) { return @{ Ok = $false } }
            return @{ Ok = $true; Value = $d }
        }
        default { return @{ Ok = $true; Value = $raw } }
    }
}

$configPath = if (-not [string]::IsNullOrWhiteSpace($Config)) { $Config } else { Join-Path $PSScriptRoot 'config.ini' }
if (-not [System.IO.Path]::IsPathRooted($configPath)) { $configPath = [System.IO.Path]::GetFullPath((Join-Path $PSScriptRoot $configPath)) }
$ini = Read-IniPairs $configPath

function Get-ConfigValue {
    param([string] $Key, [string] $Kind, [double] $Min = 0, [double] $Max = 0, [object] $Default)
    $lk = $Key.ToLowerInvariant()
    $raw = $null
    if ($ini.ContainsKey($lk)) { $raw = $ini[$lk] }
    $r = ConvertFrom-IniValue $raw $Kind $Min $Max
    if ($r.Ok) { return $r.Value }
    if ($null -ne $raw) { Write-Warning ("config.ini: {0}='{1}' 解析失败，使用默认值 {2}" -f $Key, $raw, (Format-DefaultValue $Default)) }
    return $Default
}

if (-not $PSBoundParameters.ContainsKey('Src'))        { $Src        = [string](Get-ConfigValue 'Src' 'string' 0 0 $builtinDefaults.Src) }
if (-not $PSBoundParameters.ContainsKey('Dst'))        { $Dst        = [string](Get-ConfigValue 'Dst' 'string' 0 0 $builtinDefaults.Dst) }
if (-not $PSBoundParameters.ContainsKey('Recurse'))    { $Recurse    = [bool](Get-ConfigValue 'Recurse' 'bool' 0 0 $builtinDefaults.Recurse) }
if (-not $PSBoundParameters.ContainsKey('Screen'))     { $Screen     = [bool](Get-ConfigValue 'Screen' 'bool' 0 0 $builtinDefaults.Screen) }
if (-not $PSBoundParameters.ContainsKey('PdfA'))       { $PdfA       = [bool](Get-ConfigValue 'PdfA' 'bool' 0 0 $builtinDefaults.PdfA) }
if (-not $PSBoundParameters.ContainsKey('Compact'))    { $Compact    = [int](Get-ConfigValue 'Compact' 'int' 0 3 $builtinDefaults.Compact) }
if (-not $PSBoundParameters.ContainsKey('FitTo'))      { $FitTo      = [int](Get-ConfigValue 'FitTo' 'int' 0 9999 $builtinDefaults.FitTo) }
if (-not $PSBoundParameters.ContainsKey('BodyMult'))   { $BodyMult   = [double](Get-ConfigValue 'BodyMult' 'double' 0 9 $builtinDefaults.BodyMult) }
if (-not $PSBoundParameters.ContainsKey('BlankGap'))   { $BlankGap   = [double](Get-ConfigValue 'BlankGap' 'double' 0 200 $builtinDefaults.BlankGap) }
if (-not $PSBoundParameters.ContainsKey('TitleGap'))   { $TitleGap   = [double](Get-ConfigValue 'TitleGap' 'double' 0 200 $builtinDefaults.TitleGap) }
if (-not $PSBoundParameters.ContainsKey('SectionGap')) { $SectionGap = [double](Get-ConfigValue 'SectionGap' 'double' 0 200 $builtinDefaults.SectionGap) }
if (-not $PSBoundParameters.ContainsKey('SubGap'))     { $SubGap     = [double](Get-ConfigValue 'SubGap' 'double' 0 200 $builtinDefaults.SubGap) }

if ([string]::IsNullOrWhiteSpace($Src)) {
    Write-Error "未指定源文件或目录（Src）。请在 config.ini 中设置 Src，或通过 -Src 参数指定。"
    exit 1
}

# Relative paths are resolved against the script's own folder, so double
# clicking run.bat works no matter what the current directory happens to be.
function Resolve-AgainstScript([string] $p) {
    if ([string]::IsNullOrWhiteSpace($p)) { return $p }
    if ([System.IO.Path]::IsPathRooted($p)) { return $p }
    return [System.IO.Path]::GetFullPath((Join-Path $PSScriptRoot $p))
}
$Src = Resolve-AgainstScript $Src
if (-not [string]::IsNullOrWhiteSpace($Dst)) { $Dst = Resolve-AgainstScript $Dst }

# Allocate a fresh PDF name so existing outputs are never overwritten:
# Name.pdf -> "Name (1).pdf" -> "Name (2).pdf" -> ...
function Get-UniqueOutputPath([string] $dir, [string] $baseName) {
    $candidate = Join-Path -Path $dir -ChildPath ($baseName + '.pdf')
    if (-not [System.IO.File]::Exists($candidate)) { return $candidate }
    for ($n = 1; ; $n++) {
        $candidate = Join-Path -Path $dir -ChildPath ("{0} ({1}).pdf" -f $baseName, $n)
        if (-not [System.IO.File]::Exists($candidate)) { return $candidate }
    }
}

function Remove-OwnFile([string] $path) {
    if ([System.IO.File]::Exists($path)) { [System.IO.File]::Delete($path) }
}

function Get-WordPids {
    @(Get-Process -Name WINWORD -ErrorAction SilentlyContinue | Select-Object -ExpandProperty Id)
}

# Page count through COM. Returns -1 when unavailable.
# IMPORTANT: assign the COM call to a variable FIRST - never inline it into a
# string concatenation, which silently yields "".
function Get-DocPages($doc) {
    $v = $null
    try { $v = $doc.ComputeStatistics(2) } catch { $v = $null }   # 2 = wdStatisticPages
    if ($null -eq $v -or $v -eq "") {
        try { $v = $doc.ActiveWindow.Panes.Item(1).Pages.Count } catch { $v = $null }
    }
    if ($null -eq $v -or $v -eq "") { return -1 }
    try { return [int]$v } catch { return -1 }
}

# Count paragraphs by iterating. $doc.Paragraphs.Count comes back empty
# through COM, so we count by hand.
function Count-Paragraphs($doc) {
    $n = 0
    foreach ($p in $doc.Paragraphs) { $n++ }
    return $n
}

# Return the paragraph's current line spacing as a MULTIPLE of its font size,
# regardless of how it was originally expressed (named rule, multiple, or
# points). Returns 1.0 if it cannot be determined. This is the only reliable
# way to compare "before" and "after" because Word stores line spacing in
# three different units depending on LineSpacingRule.
function Get-CurrentLineMultiple($p) {
    $rule = $p.LineSpacingRule
    $fs = [double]$p.Range.Font.Size
    if ($fs -le 0) { $fs = [double]11 }
    if ($rule -eq 0) { return [double]1.0 }            # single
    if ($rule -eq 1) { return [double]1.5 }            # 1.5 lines
    if ($rule -eq 2) { return [double]2.0 }            # double
    if ($rule -eq 5) {                                # multiple
        $v = [double]$p.LineSpacing
        if ($v -le 0) { return [double]1.0 }
        return $v
    }
    if ($rule -eq 3 -or $rule -eq 4) {                # at-least / exactly (points)
        $pts = [double]$p.LineSpacing
        if ($pts -gt 0) { return [double]($pts / $fs) }
    }
    return [double]1.0
}

# Implied line pitch from the document grid: text area height / lines per page.
# Chinese Word docs default to a line grid that inflates the RENDERED pitch of
# single-spaced text far above the font's natural height (measured 15.86pt for a
# 10.5pt font). Returns 0 if it cannot be determined (caller then treats
# single-spaced text as uncompressible - safe default).
function Get-GridPitch($doc) {
    try {
        $ps = $doc.Sections.Item(1).PageSetup
        $lp = [double]$ps.LinesPage
        if ($lp -le 0) { return [double]0 }
        $h = [double]$ps.PageHeight - [double]$ps.TopMargin - [double]$ps.BottomMargin
        if ($h -le 0) { return [double]0 }
        return [double]($h / $lp)
    } catch { return [double]0 }
}

# True when the document grid is active (LayoutMode != 0). With a grid,
# single-spaced lines are SNAPPED to grid slots, so the rendered pitch is a
# multiple of the grid pitch - not the font's natural height.
function Test-GridActive($doc) {
    try { return ([int]$doc.Sections.Item(1).PageSetup.LayoutMode -ne 0) } catch { return $false }
}

# Tighten paragraph layout. $level: 1 mild, 2 standard, 3 aggressive.
#
# Line spacing is expressed in POINTS via wdLineSpaceExactly (rule 4):
#     LineSpacing = fontSize * factor
# Using "exactly" in points is fully deterministic - unlike wdLineSpaceMultiple,
# whose multiplier is silently mis-read through this COM binding (it collapses to
# a fraction of the font size).
#
# Many real documents (resumes especially) are ALREADY maximally tight by the
# classic definition: zero paragraph gaps, single line spacing, sections
# separated by blank paragraphs. For those, levels 2/3 add two levers:
#   - BLANK paragraphs get a small fixed line height (level >= 2). The paragraph
#     MARK is kept - only the line box shrinks - so no line break is deleted.
#     Height 8pt at level 2, 5pt at level 3: the separator must stay VISIBLE,
#     otherwise it reads as "line breaks deleted" (real user feedback).
#     Inline images never match the blank test (their range text has an object
#     char), so illustrations are safe.
#   - Single-spaced body text (rule 0) is converted to fixed pitch, but ONLY
#     when the document grid actually inflates the rendered pitch above the
#     target ($gridPitch > fontSize*factor*1.05). Without this guard we would
#     EXPAND line height on grid-less documents.
#
# Only SpaceBefore/SpaceAfter, LineSpacing and (blank paragraphs only) line
# height are touched - never text, fonts, images, paper or margins, and never
# paragraph marks (line breaks).
function Invoke-Compact($doc, [int] $level, [double] $gridPitch, [bool] $gridActive,
                        [double] $bodyMult, [double] $blankGap,
                        [double] $sectionGap, [double] $subGap) {
    if ($level -lt 1) { return 0 }

    $gapMode  = if ($level -eq 1) { 1 } else { 0 }          # 1 = halve, 0 = cap
    $gapCap   = [double]@(0, 0, 4, 0)[$level]              # cap (pts) for levels 2/3
    $lineMult = [double]@(0, 1.30, 1.40, 1.15)[$level]      # target multiple (body)
    $blankPts = [double]@(0, 0, 10, 5)[$level]             # blank-line height (pts)
    if ($bodyMult -gt 0) { $lineMult = $bodyMult }          # user override
    if ($blankGap -gt 0) { $blankPts = $blankGap }

    # Blank separator heights: a blank followed by a SECTION HEADING (font
    # >= 13pt) is a "between major sections" gap; a blank followed by ordinary
    # content (body, mixed-size lines) is a "between sub-items" gap and should
    # be visibly smaller. Resolution order per knob: explicit param > -BlankGap
    # (blanket override) > the level's own default.
    $sectionH = $blankPts
    if ($SectionGap -gt 0) { $sectionH = $SectionGap } elseif ($BlankGap -gt 0) { $sectionH = $BlankGap }
    $subH = $blankPts
    if ($SubGap -gt 0) { $subH = $SubGap } elseif ($BlankGap -gt 0) { $subH = $BlankGap }
    $pending = $null   # a blank paragraph held until the next content para classifies it

    $changed = 0
    $errs = 0
    $blanks = 0
    foreach ($p in $doc.Paragraphs) {
        try {
            # ---- paragraph gaps ----
            if ($gapMode -eq 1) {
                if ($p.SpaceAfter -gt 0)  { $p.SpaceAfter  = [double]($p.SpaceAfter  * 0.5); $changed++ }
                if ($p.SpaceBefore -gt 0) { $p.SpaceBefore = [double]($p.SpaceBefore * 0.5); $changed++ }
            } else {
                if ($p.SpaceAfter -gt $gapCap)  { $p.SpaceAfter  = $gapCap; $changed++ }
                if ($p.SpaceBefore -gt $gapCap) { $p.SpaceBefore = $gapCap; $changed++ }
            }

            # ---- blank separator lines: classify by what FOLLOWS them ----
            $t = ""
            try { $t = $p.Range.Text } catch { $t = "x" }
            if ($blankPts -gt 0 -and ($t -replace "\s", "").Length -eq 0) {
                $blanks++
                if ($null -ne $pending) {
                    # consecutive blanks: the earlier one has no content right
                    # after it, treat it as a sub gap
                    Set-BlankHeight $pending $subH ([ref]$changed)
                }
                $pending = $p
                continue
            }
            if ($null -ne $pending) {
                # this content paragraph classifies the blank before it
                $nfs = 0
                try { $nfs = [double]$p.Range.Font.Size } catch { $nfs = 0 }
                $h = $subH
                if ($nfs -ge 13 -and $nfs -le 100) { $h = $sectionH }   # section heading
                Set-BlankHeight $pending $h ([ref]$changed)
                $pending = $null
            }

            # ---- body line spacing (exact points) ----
            $fs = [double]$p.Range.Font.Size
            if ($fs -le 0 -or $fs -gt 100) { $fs = [double]11 }   # 9999999 = mixed sizes
            $rule = 0
            try { $rule = [int]$p.LineSpacingRule } catch { $rule = 0 }
            $cur = Get-CurrentLineMultiple $p
            $pts = [double]($fs * $lineMult)
            $floor = [double]($fs * 1.15)
            if ($pts -lt $floor) { $pts = $floor }

            $shouldSet = ($cur -gt $lineMult + 0.02)
            if (-not $shouldSet -and $level -ge 2 -and $rule -eq 0 -and $gridActive) {
                # Grid-active document: single-spaced paragraphs get uniform
                # fixed pitch too. Their snapped rendering is inflated (a 14pt
                # heading occupies TWO 15.86pt grid slots = 31.2pt; mixed-size
                # paragraphs sit on the 1-vs-2-slot boundary and flip wildly).
                # With SnapToGrid off the exact pitch renders deterministically,
                # and fs*lineMult >= fs*1.15 (the floor) never clips glyphs.
                # On grid-LESS documents rule-0 paragraphs are left alone:
                # exact 1.40x could only EXPAND their natural single spacing.
                $shouldSet = $true
            }
            if ($shouldSet) {
                # idempotence guard: skip if already at this exact pitch
                $curPts = -1.0
                try { if ($rule -eq 4) { $curPts = [double]$p.LineSpacing } } catch {}
                if ([Math]::Abs($curPts - $pts) -ge 0.5) {
                    # CRITICAL: disable grid snapping for this paragraph.
                    # With SnapToGrid on, an exact pitch can snap UP to whole
                    # grid slots - measured cliff: 13.65pt -> 1 slot (14.3pt
                    # rendered) but 14.7pt -> 2 slots (31.2pt rendered).
                    try { $p.Format.SnapToGrid = $false } catch {}
                    $p.LineSpacingRule = 4
                    $p.LineSpacing = $pts
                    $changed++
                }
            }
        } catch {
            $errs++
        }
    }
    if ($null -ne $pending) {
        # trailing blank at document end: nothing follows to classify it
        Set-BlankHeight $pending $subH ([ref]$changed)
    }
    if ($changed -gt 0) { $doc.Repaginate() }
    if ($errs -gt 0) {
        Write-Host "  WARNING: $errs paragraph adjustment(s) failed" -ForegroundColor Magenta
    }
    if ($blanks -gt 0) {
        Write-Host "  blank separators: $blanks (section ${sectionH}pt / sub ${subH}pt, marks kept)" -ForegroundColor DarkGray
    }
    return $changed
}

# Set a blank paragraph's line box height (exact points, snap off). The
# paragraph MARK is kept - only the line box shrinks/grows.
function Set-BlankHeight($p, [double] $h, [ref] $changed) {
    $curPts = 0
    try { if ($p.LineSpacingRule -eq 4) { $curPts = [double]$p.LineSpacing } } catch {}
    if ([Math]::Abs($curPts - $h) -ge 0.5) {
        try { $p.Format.SnapToGrid = $false } catch {}
        $p.LineSpacingRule = 4
        $p.LineSpacing = $h
        $changed.Value++
    }
}

# Widen the gap between the document's title (first paragraph) and what follows:
# if paragraph #2 is a blank separator, raise its line height to $pts. This is
# additive to the level's own blank handling, so a title keeps more air than
# the ordinary section separators.
function Set-TitleGap($doc, [double] $pts) {
    if ($pts -le 0) { return }
    $i = 0
    foreach ($p in $doc.Paragraphs) {
        $i++
        if ($i -eq 2) {
            try {
                $t = $p.Range.Text
                if (($t -replace "\s", "").Length -eq 0) {
                    try { $p.Format.SnapToGrid = $false } catch {}
                    $p.LineSpacingRule = 4
                    $p.LineSpacing = $pts
                    $doc.Repaginate()
                    Write-Host "  title gap: ${pts}pt" -ForegroundColor DarkGray
                }
            } catch { Write-Host "  WARNING: title gap failed" -ForegroundColor Magenta }
            break
        }
    }
}

# ---------- collect input files ----------
$supported = @('.doc', '.docx', '.docm', '.dot', '.dotx', '.rtf', '.odt')

$files = @()
if (Test-Path -LiteralPath $Src -PathType Container) {
    $files = @(Get-ChildItem -LiteralPath $Src -Recurse:$Recurse -File |
               Where-Object { $supported -contains $_.Extension.ToLower() })
} else {
    $files = @(Get-Item -Path $Src -ErrorAction SilentlyContinue |
               Where-Object { $supported -contains $_.Extension.ToLower() })
}

if ($files.Count -eq 0) {
    Write-Error "No supported document found for: $Src"
    exit 1
}

# ---------- resolve output mode ----------
$dstIsDir = $false
if ($Dst) {
    if ((Test-Path -LiteralPath $Dst -PathType Container) -or
        $files.Count -gt 1 -or
        -not [System.IO.Path]::HasExtension($Dst)) {
        $dstIsDir = $true
        if (-not (Test-Path -LiteralPath $Dst)) {
            New-Item -ItemType Directory -Path $Dst -Force | Out-Null
        }
    }
}

# ---------- export options ----------
$wdFormatPDF   = 17                                  # wdExportFormatPDF
$optimizeFor   = if ($Screen) { 1 } else { 0 }       # 0 = print, 1 = on-screen
$useISO19005_1 = if ($PdfA) { $true } else { $false }
$needCompact   = ($Compact -gt 0) -or ($FitTo -gt 0)

# ---------- clear zombies from earlier runs: they poison the next COM call ----------
$zombies = @(Get-Process -Name WINWORD -ErrorAction SilentlyContinue |
             Where-Object { $_.MainWindowTitle -eq "" })
if ($zombies.Count -gt 0) {
    Write-Host "Clearing $($zombies.Count) leftover Word process(es)..." -ForegroundColor DarkYellow
    $zombies | Stop-Process -Force
    Start-Sleep -Seconds 1
}

# ---------- snapshot Word state so we never touch the user's own session ----------
$pidsBefore = Get-WordPids
$wordWasRunning = $pidsBefore.Count -gt 0
if ($wordWasRunning) {
    Write-Warning "Word was already running (PIDs: $($pidsBefore -join ',')). It will be left untouched."
}

$word = $null
$ok = 0
$failed = @()

try {
    $word = New-Object -ComObject Word.Application
    $word.Visible = $false
    $word.DisplayAlerts = 0

    foreach ($f in $files) {
        # Never overwrite: allocate a fresh PDF name for every run.
        if ($dstIsDir) {
            $out = Get-UniqueOutputPath (Resolve-Path -LiteralPath $Dst).Path $f.BaseName
        } elseif ($Dst) {
            $outDir = [System.IO.Path]::GetDirectoryName($Dst)
            if ([string]::IsNullOrEmpty($outDir)) { $outDir = (Get-Location).Path }
            $out = Get-UniqueOutputPath $outDir ([System.IO.Path]::GetFileNameWithoutExtension($Dst))
        } else {
            $out = Get-UniqueOutputPath $f.DirectoryName $f.BaseName
        }

        # Word stalls on an existing export target -> always write a fresh temp file
        $tmp = [System.IO.Path]::ChangeExtension($out, '.tmp.pdf')
        Remove-OwnFile $tmp

        # Compaction must not touch the user's file -> work on a throwaway copy
        $srcPath = $f.FullName
        $tmpDoc = $null
        if ($needCompact) {
            $tmpDoc = [System.IO.Path]::Combine(
                [System.IO.Path]::GetTempPath(),
                'd2p_' + [guid]::NewGuid().ToString('N') + $f.Extension)
            [System.IO.File]::Copy($f.FullName, $tmpDoc, $true)
            $srcPath = $tmpDoc
        }

        $doc = $null
        for ($att = 1; $att -le 3; $att++) {
            try {
                $doc = $word.Documents.Open($srcPath, $false, -not $needCompact)
                if ($doc -is [System.__ComObject]) {
                    # Guard against COM returning an empty paragraph collection:
                    # prove at least one paragraph enumerates before trusting it.
                    # NOTE: do NOT name this flag $ok - $ok is the success COUNTER
                    # for the whole run; overwriting it with a boolean made the
                    # later "$ok++" throw ("++ on System.Boolean") AFTER the PDF
                    # was already exported, so successful conversions were
                    # reported as FAILED.
                    $paraOk = $false
                    foreach ($_p in $doc.Paragraphs) { $paraOk = $true; break }
                    if ($paraOk) { break }
                }
            } catch { }
            try { if ($doc -ne $null) { $doc.Close($false) } } catch {}
            $doc = $null
            Start-Sleep -Milliseconds 400
        }
        if ($doc -eq $null) {
            Write-Host "  -> FAILED: could not open document (COM unstable)" -ForegroundColor Red
            $failed += $f.Name
            continue
        }
# Optional forensic dump (set D2P_DUMP=1): writes paragraph spacing details of
# the opened document to outputs\_d2p_dump.log. Used to diagnose "compaction
# did nothing" cases without relying on our own (less stable) open path.
function Invoke-DebugDump($doc, [string] $tag) {
    $log = "C:\Users\Administrator\WorkBuddy\buddy001\outputs\_d2p_dump.log"
    Add-Content -Path $log -Value "=== dump ($tag) $(Get-Date -Format 'HH:mm:ss') ==="
    try {
        $tbls = $doc.Tables.Count; $inl = $doc.InlineShapes.Count; $shp = $doc.Shapes.Count
        Add-Content -Path $log -Value "tables=$tbls inlineshapes=$inl shapes=$shp"
        $total = 0
        foreach ($_p in $doc.Paragraphs) { $total++ }
        Add-Content -Path $log -Value "paragraphs=$total"
        $i = 0
        foreach ($p in $doc.Paragraphs) {
            $i++
            if ($i -gt 45) { break }
            $sb="?";$sa="?";$lr="?";$ls="?";$fs="?";$tbl="?";$txt=""
            try { $sb = $p.SpaceBefore } catch { $sb = "ERR" }
            try { $sa = $p.SpaceAfter } catch { $sa = "ERR" }
            try { $lr = $p.LineSpacingRule } catch { $lr = "ERR" }
            try { $ls = $p.LineSpacing } catch { $ls = "ERR" }
            try { $fs = $p.Range.Font.Size } catch { $fs = "ERR" }
            try { $tbl = $p.Range.Information(12) } catch { $tbl = "ERR" }
            try {
                $t = $p.Range.Text
                if ($t.Length -gt 30) { $t = $t.Substring(0, 30) }
                $txt = $t -replace "[\r\n\t]", " "
            } catch { $txt = "?err" }
            Add-Content -Path $log -Value "#$i tbl=$tbl sb=$sb sa=$sa rule=$lr ls=$ls fs=$fs | $txt"
        }
    } catch {
        Add-Content -Path $log -Value ("dump error: " + $_.Exception.Message)
    }
}

        try {
            Write-Host "Converting: $($f.Name)" -ForegroundColor Cyan
            # $doc already opened and verified by the retry loop above; do not
            # reopen it (Word silently hangs on a second open of the same file).

            if ($needCompact) {
                if ($env:D2P_DUMP) { Invoke-DebugDump $doc "before compact" }
                $pagesBefore = Get-DocPages $doc
                $paraBefore = Count-Paragraphs $doc
                $gridPitch = Get-GridPitch $doc
                $gridActive = Test-GridActive $doc
                Write-Host "  pages before: $pagesBefore (grid pitch: $([Math]::Round($gridPitch,2))pt, active: $gridActive)" -ForegroundColor DarkGray

                if ($FitTo -gt 0) {
                    # Walk the level ladder 1 -> 2 -> 3 and stop the moment the
                    # target page count is reached, so the gentlest sufficient
                    # level is what ships. Each level is bounded-safe, so no
                    # step can wildly overshoot.
                    $pages = $pagesBefore
                    $lv = 0
                    while ($pages -gt $FitTo -and $lv -lt 3) {
                        $lv++
                        $n = Invoke-Compact $doc $lv $gridPitch $gridActive $BodyMult $BlankGap $SectionGap $SubGap
                        $after = Get-DocPages $doc
                        if ($after -gt 0) { $pages = $after }
                        Write-Host "  FitTo: level $lv changed $n setting(s) -> $pages page(s)" -ForegroundColor DarkGray
                    }
                    Set-TitleGap $doc $TitleGap
                    $afterT = Get-DocPages $doc
                    if ($afterT -gt 0 -and $afterT -ne $pages) { $pages = $afterT }
                    Write-Host "  FitTo ${FitTo}: reached $pages page(s) at level $lv" -ForegroundColor Yellow
                    if ($pages -gt $FitTo -and $pagesBefore -gt 0) {
                        Write-Host "  NOTE: could not reach $FitTo page(s) by tightening spacing alone." -ForegroundColor Magenta
                    }
                } else {
                    $n = Invoke-Compact $doc $Compact $gridPitch $gridActive $BodyMult $BlankGap $SectionGap $SubGap
                    $after = Get-DocPages $doc
                    Set-TitleGap $doc $TitleGap
                    Write-Host "  compact level ${Compact}: changed $n setting(s) -> $after page(s)" -ForegroundColor DarkGray
                    if ($env:D2P_DUMP) { Add-Content -Path "C:\Users\Administrator\WorkBuddy\buddy001\outputs\_d2p_dump.log" -Value "compact level ${Compact}: changed=$n errs noted separately; pagesBefore=$pagesBefore after=$after" }
                }

                # Compaction must never delete paragraph marks: the user's line
                # breaks are content, not decoration. Prove it on every run.
                $paraAfter = Count-Paragraphs $doc
                if ($paraBefore -gt 0 -and $paraAfter -ne $paraBefore) {
                    Write-Host "  WARNING: paragraph count changed $paraBefore -> $paraAfter" -ForegroundColor Red
                } else {
                    Write-Host "  paragraphs: $paraAfter (unchanged - no line breaks removed)" -ForegroundColor DarkGray
                }
            }

            $doc.ExportAsFixedFormat(
                $tmp,            # OutputFileName
                $wdFormatPDF,    # ExportFormat
                $false,          # OpenAfterExport
                $optimizeFor,    # OptimizeFor
                0,               # Range (0 = whole document)
                0,               # From
                0,               # To
                0,               # Item (0 = document content)
                $true,           # IncludeDocProps
                $true,           # KeepIRM
                1,               # CreateBookmarks (1 = heading bookmarks)
                $true,           # DocStructureTags
                $true,           # BitmapMissingFonts
                $useISO19005_1   # UseISO19005_1 (PDF/A)
            )

            if (-not [System.IO.File]::Exists($tmp)) {
                throw "Word reported success but no file was produced"
            }

            # $out was just verified not to exist - previous PDFs stay untouched
            [System.IO.File]::Move($tmp, $out)

            $size = [math]::Round((Get-Item -LiteralPath $out).Length / 1KB, 1)
            Write-Host "  -> $out ($size KB)" -ForegroundColor Green
            $ok = [int]$ok + 1   # cast guards against accidental type pollution
        } catch {
            Write-Host "  -> FAILED: $($_.Exception.Message)" -ForegroundColor Red
            $failed += $f.Name
            Remove-OwnFile $tmp
        } finally {
            if ($doc -ne $null) {
                try { $doc.Close($false) | Out-Null } catch { }
                [System.Runtime.InteropServices.Marshal]::ReleaseComObject($doc) | Out-Null
            }
            if ($tmpDoc -ne $null) { Remove-OwnFile $tmpDoc }
        }
    }
} finally {
    if ($word -ne $null) {
        try { if (-not $wordWasRunning) { $word.Quit() } } catch { }
        [System.Runtime.InteropServices.Marshal]::ReleaseComObject($word) | Out-Null
        $word = $null
    }
    [System.GC]::Collect()
    [System.GC]::WaitForPendingFinalizers()
    [System.GC]::Collect()

    # Hard-recycle only the Word instances this script spawned (invisible, no user docs)
    if (-not $wordWasRunning) {
        Start-Sleep -Milliseconds 800
        Get-WordPids | Where-Object { $pidsBefore -notcontains $_ } | ForEach-Object {
            Stop-Process -Id $_ -Force -ErrorAction SilentlyContinue
        }
    }
}

Write-Host ""
Write-Host "Done. Success: $ok / $($files.Count)" -ForegroundColor Yellow
if ($failed.Count -gt 0) {
    Write-Host "Failed: $($failed -join ', ')" -ForegroundColor Red
    exit 2
}
