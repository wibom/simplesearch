<#
.SYNOPSIS
    Self-test runner for simplesearch: runs the case table against a fixture search root.
.DESCRIPTION
    Framework-free (no Pester). Runs the tool as a real command (a child PowerShell process, the same
    edition as this one) and compares only external behaviour: hits on stdout (order-insensitive),
    skipped items and their summary line on stderr, and the exit code. Must stay Windows PowerShell 5.1-compatible.
    -Only runs just the cases whose names match a wildcard pattern.
    Fixtures are generated afresh (also by the self-test bundle, on the machine under test) unless
    -UseExistingFixtures; links, ACLs, attributes and long paths are added afterwards by
    New-RuntimeFixtures.ps1 and undone at the end. Cases marked OnlyOn another platform are not run (NOT RUN line).
    Real Word samples (gitignored, -RealRoot) run with their own local Cases.psd1 when present, else a NOT RUN line.
    The report starts with a header identifying the tool and environment (see ADR-0001).
    Exit code: 0 when every case passes, 1 otherwise.
#>
[CmdletBinding()]
param(
    [string]$Tool = (Join-Path (Split-Path -Parent $PSScriptRoot) 'simplesearch.ps1'),
    [string]$Cases = (Join-Path $PSScriptRoot 'Cases.psd1'),
    [string]$FixtureRoot = (Join-Path ([IO.Path]::GetTempPath()) 'simplesearch-fixtures'),
    [switch]$UseExistingFixtures,
    # Real Word-authored samples and their local Cases.psd1 (gitignored; may be absent). Case paths are relative to it.
    [string]$RealRoot = (Join-Path (Join-Path $PSScriptRoot 'fixtures') 'real'),
    # Run only the cases whose names match this wildcard pattern (e.g. 'encodings*'), for a quick loop.
    [string]$Only = '*',
    # Set by the self-test bundle: its build time and the SHA-256 of its payload, for the report header.
    [string]$Bundle = ''
)

$ErrorActionPreference = 'Stop'

$onWindows = [Environment]::OSVersion.Platform -eq 'Win32NT'
# A tool that loops (e.g. through a junction) must fail its case, not hang the run.
$toolTimeoutMs = 120000

# Quote one argument for a Windows-style command line (MSVCRT rules; .NET on Linux parses the same way).
function ConvertTo-CommandLineArgument([string]$Value) {
    if ($Value.Length -gt 0 -and $Value -notmatch '[\s"]') { return $Value }
    $sb = New-Object System.Text.StringBuilder
    [void]$sb.Append('"')
    $slashes = 0
    foreach ($c in $Value.ToCharArray()) {
        if ($c -eq '\') { $slashes++; continue }
        if ($c -eq '"') { [void]$sb.Append('\', 2 * $slashes + 1) }
        elseif ($slashes -gt 0) { [void]$sb.Append('\', $slashes) }
        $slashes = 0
        [void]$sb.Append($c)
    }
    [void]$sb.Append('\', 2 * $slashes)
    [void]$sb.Append('"')
    return $sb.ToString()
}

# The PowerShell that runs the tool: powershell.exe on 5.1 (even when this runs in the ISE), else this pwsh.
function Get-PowerShellExe {
    if ($PSVersionTable.PSEdition -eq 'Core') { return [Diagnostics.Process]::GetCurrentProcess().MainModule.FileName }
    return (Join-Path $PSHOME 'powershell.exe')
}

function Invoke-Tool([string[]]$Arguments) {
    $psi = New-Object System.Diagnostics.ProcessStartInfo
    $psi.FileName = Get-PowerShellExe
    $all = @('-NoProfile', '-NonInteractive', '-File', $Tool) + $Arguments
    $psi.Arguments = ($all | ForEach-Object { ConvertTo-CommandLineArgument $_ }) -join ' '
    $psi.UseShellExecute = $false
    $psi.RedirectStandardOutput = $true
    $psi.RedirectStandardError = $true
    # The child shares this console, so it writes redirected output in the console encoding
    # (OEM code page on Windows PowerShell 5.1, UTF-8 on pwsh 7 / Linux).
    $psi.StandardOutputEncoding = [Console]::OutputEncoding
    $psi.StandardErrorEncoding = [Console]::OutputEncoding
    $p = [Diagnostics.Process]::Start($psi)
    $out = $p.StandardOutput.ReadToEndAsync()
    $err = $p.StandardError.ReadToEndAsync()
    $exitCode = 'timeout'
    if ($p.WaitForExit($toolTimeoutMs)) { $exitCode = $p.ExitCode }
    else { try { $p.Kill() } catch { }; [void]$p.WaitForExit(5000) }
    New-Object psobject -Property @{
        Stdout   = @($out.Result -split '\r?\n' | Where-Object { $_ -ne '' })
        Stderr   = @($err.Result -split '\r?\n' | Where-Object { $_ -ne '' })
        ExitCode = $exitCode
    }
}

# A PowerShell single-quoted string literal.
function ConvertTo-PowerShellLiteral([string]$Value) { return "'" + ($Value -replace "'", "''") + "'" }

# Runs the tool in a runspace of this process, as typed in a PowerShell session: the arguments are quoted,
# then $SessionText is appended as is, for PowerShell's own parser to split (see ADR-0002 for how a session
# and -File differ). Also the only place Write-Progress records can be read (the console host draws them,
# never on a redirected stream). The tool writes stderr straight to the console, so in-process it would land
# in this report: an in-process run must print no skipped items or errors; Stderr is always empty here.
# -> Stdout, Stderr, ExitCode (as Invoke-Tool), Progress, Ms (the whole run, start-up included).
function Invoke-ToolInProcess([string[]]$Arguments, [string]$SessionText = '') {
    $line = '& ' + ((@($Tool) + $Arguments | ForEach-Object { ConvertTo-PowerShellLiteral $_ }) -join ' ') + ' ' + $SessionText
    $ps = [powershell]::Create()
    try {
        [void]$ps.AddScript($line)
        $clock = [Diagnostics.Stopwatch]::StartNew()
        $out = $ps.Invoke()
        # $null if the tool ever ended without 'exit': shows as an empty actual exit code.
        $exitCode = $ps.Runspace.SessionStateProxy.GetVariable('LASTEXITCODE')
        New-Object psobject -Property @{
            Stdout   = @($out | ForEach-Object { [string]$_ })
            Stderr   = @()
            ExitCode = $exitCode
            Progress = @($ps.Streams.Progress)
            Ms       = $clock.ElapsedMilliseconds
        }
    }
    finally { $ps.Dispose() }
}

# Case paths are written with '/'; turn them into full paths under the fixture root (or -Base).
function Resolve-FixturePath([string]$Relative, [string]$Base = $FixtureRoot) {
    $full = $Base
    foreach ($part in ($Relative -split '/')) { if ($part) { $full = Join-Path $full $part } }
    return $full
}

# At most 5 items, so a runaway result (e.g. a followed loop) stays readable in the report.
function Format-Items([string[]]$Items) {
    if (-not $Items -or $Items.Count -eq 0) { return '(none)' }
    if ($Items.Count -le 5) { return ($Items -join ' | ') }
    return (($Items[0..4] -join ' | ') + (' | ... ({0} in all)' -f $Items.Count))
}

# Sorted, duplicate-preserving comparison: a hit listed twice must fail.
function Test-SameItems([string[]]$Expected, [string[]]$Actual) {
    $e = @($Expected | Sort-Object)
    $a = @($Actual | Sort-Object)
    if ($e.Count -ne $a.Count) { return $false }
    for ($i = 0; $i -lt $e.Count; $i++) { if ($e[$i] -cne $a[$i]) { return $false } }
    return $true
}

# A script's syntax tree (the tool's by default) -> @{ Ast; Errors }.
function Get-ScriptAst([string]$Path = $Tool) {
    $tokens = $null; $errors = $null
    $ast = [System.Management.Automation.Language.Parser]::ParseFile($Path, [ref]$tokens, [ref]$errors)
    return @{ Ast = $ast; Errors = $errors }
}

# Static check: a script (the tool by default) must parse, and (when the parser knows them) use no
# PowerShell 7-only syntax.
# The released bytes: ASCII with Windows (CRLF) line endings, the form a Notepad paste or a copy to Windows keeps,
# so the published SHA-256 still matches on the server. -> problems.
function Test-ToolBytes([string]$Path = $Tool) {
    $bytes = [IO.File]::ReadAllBytes($Path)
    $bareLf = 0
    $nonAscii = 0
    for ($i = 0; $i -lt $bytes.Length; $i++) {
        if ($bytes[$i] -gt 127) { $nonAscii++ }
        elseif ($bytes[$i] -eq 10 -and ($i -eq 0 -or $bytes[$i - 1] -ne 13)) { $bareLf++ }
    }
    if ($bareLf -gt 0) { "$bareLf line(s) end in LF, not CRLF" }
    if ($nonAscii -gt 0) { "$nonAscii non-ASCII byte(s)" }
}

function Test-ScriptSyntax([string]$Path = $Tool) {
    $parsed = Get-ScriptAst $Path
    $ast = $parsed.Ast
    $problems = @($parsed.Errors | ForEach-Object { "parse error line $($_.Extent.StartLineNumber): $($_.Message)" })
    $sevenOnly = $ast.FindAll({
            param($n)
            $type = $n.GetType().Name
            ($type -eq 'TernaryExpressionAst') -or
            ($type -eq 'PipelineChainAst') -or
            ($type -eq 'BinaryExpressionAst' -and "$($n.Operator)" -eq 'QuestionQuestion') -or
            ($type -eq 'AssignmentStatementAst' -and "$($n.Operator)" -eq 'QuestionQuestionEquals') -or
            ($n -is [System.Management.Automation.Language.MemberExpressionAst] -and $n.PSObject.Properties['NullConditional'] -and $n.NullConditional) -or
            ($type -eq 'CommandParameterAst' -and $n.ParameterName -eq 'Parallel') -or
            ($type -eq 'NamedBlockAst' -and "$($n.BlockKind)" -eq 'Clean')
        }, $true)
    $problems += @($sevenOnly | ForEach-Object { "7-only syntax line $($_.Extent.StartLineNumber): $($_.Extent.Text)" })
    return $problems
}

# Doc check: the command line of every comment-based help example must appear as a line of the README beside
# the tool, so the two cannot drift apart. -> problems, or $null when there is no README (the bundle ships none).
function Test-HelpExamplesInReadme {
    $readme = Join-Path (Split-Path -Parent $Tool) 'README.md'
    if (-not (Test-Path -LiteralPath $readme)) { return $null }
    $lines = @(Get-Content -LiteralPath $readme -Encoding UTF8 | ForEach-Object { $_.Trim() })
    $help = (Get-ScriptAst).Ast.GetHelpContent()
    $problems = @()
    if (-not $help -or $help.Examples.Count -eq 0) { return @('no help examples found') }
    foreach ($example in $help.Examples) {
        $command = @($example -split '\r?\n' | ForEach-Object { $_.Trim() } | Where-Object { $_ })[0]
        if ($lines -cnotcontains $command) { $problems += "help example not in README: $command" }
    }
    return , $problems
}

# Doc check: every '.\simplesearch.ps1 ...' line of the simple guide beside the tool parses and names only the
# tool's own parameters (read from its $ParameterNames table), so a typo in the guide cannot slip through.
# -> problems, or $null when there is no guide (the bundle ships none).
function Test-SimpleGuideCommands {
    $guide = Join-Path (Split-Path -Parent $Tool) 'simple-guide.md'
    if (-not (Test-Path -LiteralPath $guide)) { return $null }
    $table = (Get-ScriptAst).Ast.Find({ param($n)
            $n -is [System.Management.Automation.Language.AssignmentStatementAst] -and $n.Left.Extent.Text -eq '$ParameterNames'
        }, $true)
    if (-not $table) { return @('no $ParameterNames table in the tool') }
    $known = @($table.Right.Expression.SafeGetValue().Values)
    $commands = @(Get-Content -LiteralPath $guide -Encoding UTF8 | ForEach-Object { $_.Trim() } | Where-Object { $_ -like '.\simplesearch.ps1*' })
    if ($commands.Count -eq 0) { return @('no .\simplesearch.ps1 commands in the guide') }
    $problems = @()
    foreach ($command in $commands) {
        $tokens = $null; $errors = $null
        $ast = [System.Management.Automation.Language.Parser]::ParseInput($command, [ref]$tokens, [ref]$errors)
        if ($errors.Count -gt 0) { $problems += "does not parse: $command"; continue }
        $problems += @($ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.CommandParameterAst] }, $true) |
                Where-Object { $_.Parent.GetCommandName() -eq '.\simplesearch.ps1' -and $known -notcontains $_.ParameterName } |
                ForEach-Object { "unknown parameter -$($_.ParameterName): $command" })
    }
    return , $problems
}

function Get-OsBuild {
    $build = [Environment]::OSVersion.VersionString
    $key = 'HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion'
    if (Test-Path -LiteralPath $key) {
        $cv = Get-ItemProperty -LiteralPath $key
        # DisplayVersion exists from 20H2; older servers only have ReleaseId. The build number is what counts
        # (ProductName still says "Windows 10" on Windows 11).
        $release = $cv.DisplayVersion
        if (-not $release) { $release = $cv.ReleaseId }
        $build = '{0} {1} build {2}.{3}' -f $cv.ProductName, $release, $cv.CurrentBuild, $cv.UBR
    }
    return $build
}

# Header: identifies exactly what was tested and where, so a stale paste or unusual environment shows.
function Write-ReportHeader {
    $culture = [Globalization.CultureInfo]::CurrentCulture
    $ps = '{0} {1}' -f $PSVersionTable.PSVersion, $PSVersionTable.PSEdition
    if ($PSVersionTable.CLRVersion) { $ps += ', CLR {0}' -f $PSVersionTable.CLRVersion }
    $fields = [ordered]@{
        'tool'       = (Invoke-Tool @('-Version')).Stdout -join ' '
        'sha256'     = (Get-FileHash -LiteralPath $Tool -Algorithm SHA256).Hash
        'bundle'     = $(if ($Bundle) { $Bundle } else { 'none (run from source)' })
        'powershell' = $ps
        'os'         = Get-OsBuild
        'culture'    = '{0} (UI {1})' -f $culture.Name, [Globalization.CultureInfo]::CurrentUICulture.Name
        'codepages'  = 'ANSI {0}, OEM {1}, console {2}' -f $culture.TextInfo.ANSICodePage, $culture.TextInfo.OEMCodePage, [Console]::OutputEncoding.CodePage
        'language'   = $ExecutionContext.SessionState.LanguageMode
        'policy'     = Get-ExecutionPolicy
    }
    Write-Output 'simplesearch self-test'
    foreach ($k in $fields.Keys) { Write-Output ('{0,-11} {1}' -f ($k + ':'), $fields[$k]) }
}

Write-ReportHeader

if (-not $UseExistingFixtures) { & (Join-Path $PSScriptRoot 'New-Fixtures.ps1') -Root $FixtureRoot }

$runtimeFixtures = Join-Path $PSScriptRoot 'New-RuntimeFixtures.ps1'

# The fixture root as seen through the local administrative share (\\localhost\C$\...), or $null when unreachable.
function Get-UncFixtureRoot {
    if (-not $onWindows -or $FixtureRoot -notmatch '^([A-Za-z]):\\(.*)$') { return $null }
    $unc = '\\localhost\{0}$\{1}' -f $Matches[1], $Matches[2]
    try { if (Test-Path -LiteralPath $unc -PathType Container) { return $unc } } catch { }
    return $null
}

$script:passed = 0
$script:failed = 0
$script:notRun = 0

# One PASS/FAIL line per case; on failure, one indented line per problem (expected vs actual); then any notes.
function Write-Result([string]$Name, [string[]]$Problems, [string[]]$Notes) {
    if (-not $Problems -or $Problems.Count -eq 0) { $script:passed++; Write-Output "PASS  $Name" }
    else {
        $script:failed++
        Write-Output "FAIL  $Name"
        $Problems | ForEach-Object { Write-Output "        $_" }
    }
    $Notes | Where-Object { $_ } | ForEach-Object { Write-Output "        note: $_" }
}

# A case that cannot run here (other platform, no UNC access); "skipped" is reserved for skipped items.
function Write-NotRun([string]$Name, [string]$Why) {
    $script:notRun++
    Write-Output "NOT RUN  $Name ($Why)"
}

# The line the tool ends stderr with when anything was skipped:
# 'simplesearch: <n> item(s) not searched (<reason>: <count>; ...)[; add -ShowSkipped to list them]'.
$summaryPattern = '^simplesearch: (\d+) items? not searched \((.+)\)(; add -ShowSkipped to list them)?$'
# A listed skipped item: 'skipped <file|directory> (<reason>): <full path>'.
$skippedPattern = '^skipped (file|directory) \(([^)]*)\): (.*)$'

# Checks the summary line -> problems (none: no output). Listed: it counts the skipped items on stderr, by
# reason, with no hint. Unlisted: no item on stderr, $ExpectedCount items, and the hint. Nothing skipped: no summary.
function Test-SkippedSummary([string[]]$Stderr, $SkippedItems, [bool]$Listed, [int]$ExpectedCount) {
    $items = @($SkippedItems)
    $total = $ExpectedCount
    if ($Listed) { $total = $items.Count }
    elseif ($items.Count -gt 0) { "skipped: expected none listed without -ShowSkipped, actual $(Format-Items @($items | ForEach-Object { $_.Path }))" }
    $summaries = @($Stderr | Where-Object { $_ -match $summaryPattern })
    if ($total -eq 0) {
        if ($summaries.Count -gt 0) { "summary: expected none, actual $(Format-Items $summaries)" }
        return
    }
    if ($summaries.Count -ne 1 -or $Stderr[-1] -cne $summaries[0]) {
        "summary: expected one summary line, last on stderr; actual $(Format-Items $summaries)"
        return
    }
    [void]($summaries[0] -match $summaryPattern)
    $count = [int]$Matches[1]
    $groups = @($Matches[2] -split '; ')
    $hint = [bool]$Matches[3]
    if ($count -ne $total) { "summary: expected $total items, actual $count" }
    if ($hint -eq $Listed) { "summary: expected the -ShowSkipped hint only without -ShowSkipped: $($summaries[0])" }
    if ($Listed) {
        $byReason = New-Object System.Collections.Hashtable  # case-sensitive keys, like the tool's counts
        foreach ($i in $items) { $byReason[$i.Reason] = 1 + [int]$byReason[$i.Reason] }
        $expectedGroups = @($byReason.Keys | ForEach-Object { '{0}: {1}' -f $_, $byReason[$_] })
        if (-not (Test-SameItems $expectedGroups $groups)) {
            "summary: expected counts $(Format-Items $expectedGroups), actual $(Format-Items $groups)"
        }
    }
}

# Runs one case -> @{ Problems; Notes }.
function Invoke-Case($Case, [string]$Base) {
    $toolArgs = @()
    # A search lists its skipped items (-ShowSkipped, first, so it comes before any --), unless the case says
    # ShowSkipped = $false; then only the summary line says what was skipped. Session cases keep their command
    # line as typed (they expect nothing skipped).
    $listed = $true
    if ($Case.ContainsKey('ShowSkipped')) { $listed = [bool]$Case.ShowSkipped }
    if ($listed -and $Case.ContainsKey('Root') -and -not $Case.ContainsKey('Session')) { $toolArgs += '-ShowSkipped' }
    if ($Case.ContainsKey('Root')) { $toolArgs += Resolve-FixturePath $Case.Root $Base }
    if ($Case.ContainsKey('Term')) { $toolArgs += $Case.Term }
    if ($Case.ContainsKey('Include')) { $toolArgs += '-Include'; $toolArgs += ($Case.Include -join ',') }
    if ($Case.ContainsKey('Args')) { $toolArgs += $Case.Args }
    # A case may pass the switch itself (any letter case, as PowerShell's -eq compares).
    if (@($toolArgs | Where-Object { $_ -eq '-ShowSkipped' }).Count -gt 0) { $listed = $true }

    $inSession = $Case.ContainsKey('Session')
    if ($inSession) { $r = Invoke-ToolInProcess $toolArgs $Case.Session }
    else { $r = Invoke-Tool $toolArgs }
    $why = @()
    $notes = @()

    if ($r.ExitCode -ne $Case.Exit) { $why += "exit: expected $($Case.Exit), actual $($r.ExitCode)" }

    # Skipped items: 'skipped <file|directory> (<reason>): <full path>'
    $skippedItems = @($r.Stderr | ForEach-Object {
            if ($_ -match $skippedPattern) {
                New-Object psobject -Property @{ Kind = $Matches[1]; Reason = $Matches[2]; Path = $Matches[3] }
            }
        })
    $hits = @($r.Stdout)
    if ($Case.Exit -ne 2) { $why += @(Test-SkippedSummary $r.Stderr $skippedItems $listed @($Case.Skipped).Count) }

    # Behaviour that depends on the machine (e.g. long paths on 5.1): exactly one item under the given
    # directory, as a hit or as a skipped item; the note records which.
    if ($Case.ContainsKey('HitOrSkippedUnder')) {
        $prefix = (Resolve-FixturePath $Case.HitOrSkippedUnder $Base) + [IO.Path]::DirectorySeparatorChar
        $underHits = @($hits | Where-Object { $_.StartsWith($prefix, [StringComparison]::Ordinal) })
        $underSkipped = @($skippedItems | Where-Object { $_.Path.StartsWith($prefix, [StringComparison]::Ordinal) })
        $hits = @($hits | Where-Object { -not $_.StartsWith($prefix, [StringComparison]::Ordinal) })
        $skippedItems = @($skippedItems | Where-Object { -not $_.Path.StartsWith($prefix, [StringComparison]::Ordinal) })
        if ($underHits.Count + $underSkipped.Count -ne 1) {
            $why += "under $($Case.HitOrSkippedUnder): expected one hit or skipped item, actual hits $(Format-Items $underHits), skipped $(Format-Items @($underSkipped | ForEach-Object { $_.Path }))"
        }
        elseif ($underHits.Count -eq 1) { $notes += "read as a hit: $($underHits[0])" }
        else {
            $notes += "skipped $($underSkipped[0].Kind) ($($underSkipped[0].Reason)): $($underSkipped[0].Path)"
            if ($Case.ContainsKey('SkipReason') -and $underSkipped[0].Reason -ne $Case.SkipReason) {
                $why += "under $($Case.HitOrSkippedUnder): expected reason '$($Case.SkipReason)', actual '$($underSkipped[0].Reason)'"
            }
        }
    }

    if ($Case.ContainsKey('StdoutMatch')) {
        if (($hits -join "`n") -notmatch $Case.StdoutMatch) {
            $why += "stdout: expected /$($Case.StdoutMatch)/, actual $(Format-Items $hits)"
        }
    }
    else {
        $expectedHits = @($Case.Hits | ForEach-Object { Resolve-FixturePath $_ $Base })
        if (-not (Test-SameItems $expectedHits $hits)) {
            $why += "hits: expected $(Format-Items $expectedHits), actual $(Format-Items $hits)"
        }
    }

    # Unlisted, the paths cannot be checked; Test-SkippedSummary checks their number.
    if ($listed) {
        $actualSkipped = @($skippedItems | ForEach-Object { $_.Path })
        $expectedSkipped = @($Case.Skipped | ForEach-Object { Resolve-FixturePath $_ $Base })
        if (-not (Test-SameItems $expectedSkipped $actualSkipped)) {
            $why += "skipped: expected $(Format-Items $expectedSkipped), actual $(Format-Items $actualSkipped)"
        }
    }

    # Outside errors (exit 2), stderr holds skipped items and the summary only: nothing else (e.g. progress) may leak into it.
    if ($Case.Exit -ne 2) {
        $otherLines = @($r.Stderr | Where-Object { $_ -notmatch $skippedPattern -and $_ -notmatch $summaryPattern })
        if ($otherLines.Count -gt 0) { $why += "stderr: expected skipped items and summary only, actual $(Format-Items $otherLines)" }
    }

    # Progress = @{ MinUpdates = <n>; FewerThan = <n>; Status = <regex> }: the number of updates (Completed
    # records aside) within [MinUpdates, FewerThan), every status matching; when there were updates, the last
    # record clears the bar. The note gives the count and run time, to tune the fixture by.
    if ($Case.ContainsKey('Progress')) {
        $p = $Case.Progress
        # A child-process case runs once more in-process, where progress can be read.
        $run = $r
        if (-not $inSession) { $run = Invoke-ToolInProcess $toolArgs }
        $records = $run.Progress
        $updates = @($records | Where-Object { $_.RecordType -ne 'Completed' })
        $notes += "progress: $($updates.Count) update(s), in-process run $($run.Ms) ms"
        $min = 0
        if ($p.ContainsKey('MinUpdates')) { $min = $p.MinUpdates }
        if ($updates.Count -lt $min -or $updates.Count -ge $p.FewerThan) {
            $why += "progress: expected $min to $($p.FewerThan - 1) updates, actual $($updates.Count)"
        }
        if ($p.ContainsKey('Status')) {
            $statuses = @($updates | ForEach-Object { $_.StatusDescription })
            $bad = @($statuses | Where-Object { $_ -notmatch $p.Status })
            if ($bad.Count -gt 0) { $why += "progress: expected statuses /$($p.Status)/, actual $(Format-Items $bad)" }
        }
        if ($updates.Count -gt 0 -and $records[-1].RecordType -ne 'Completed') { $why += 'progress: expected a final Completed record' }
    }

    if ($Case.ContainsKey('StderrMatch') -and (($r.Stderr -join "`n") -notmatch $Case.StderrMatch)) {
        $why += "stderr: expected /$($Case.StderrMatch)/, actual $(Format-Items $r.Stderr)"
    }
    return @{ Problems = $why; Notes = $notes }
}

try {
    # Inside the try: whatever setup managed to create is undone in the finally, even if it then failed.
    & $runtimeFixtures -Root $FixtureRoot | ForEach-Object { Write-Output "note: $_" }
    Write-Result 'tool file is ASCII with CRLF line endings (the published SHA-256 is of these bytes)' @(Test-ToolBytes)
    Write-Result 'tool uses Windows PowerShell 5.1 syntax only' @(Test-ScriptSyntax)
    # The generators run on the machine under test too (the bundle generates its fixtures there).
    $generatorProblems = @('New-Fixtures.ps1', 'New-RuntimeFixtures.ps1' | ForEach-Object {
            $name = $_
            Test-ScriptSyntax (Join-Path $PSScriptRoot $name) | ForEach-Object { "${name}: $_" }
        })
    Write-Result 'fixture generators use Windows PowerShell 5.1 syntax only' $generatorProblems
    $readmeProblems = Test-HelpExamplesInReadme
    if ($null -eq $readmeProblems) { Write-NotRun 'help examples appear in the README' 'no README beside the tool' }
    else { Write-Result 'help examples appear in the README' @($readmeProblems) }
    $guideProblems = Test-SimpleGuideCommands
    if ($null -eq $guideProblems) { Write-NotRun 'simple guide commands use the tool''s parameters' 'no simple-guide.md beside the tool' }
    else { Write-Result 'simple guide commands use the tool''s parameters' @($guideProblems) }

    $uncRoot = Get-UncFixtureRoot
    # Each case with the root its paths are relative to: the generated fixtures, then the real samples.
    $runs = @((Import-PowerShellDataFile -LiteralPath $Cases).Cases | ForEach-Object { @{ Case = $_; Base = $FixtureRoot } })
    $realCases = Join-Path $RealRoot 'Cases.psd1'
    $realMissing = $null
    if (-not (Test-Path -LiteralPath $RealRoot -PathType Container)) { $realMissing = "no real-samples directory $RealRoot" }
    elseif (-not (Test-Path -LiteralPath $realCases -PathType Leaf)) { $realMissing = "no Cases.psd1 in $RealRoot" }
    if ($realMissing) { if ('real samples' -like $Only) { Write-NotRun 'real samples' $realMissing } }
    else {
        $runs += @((Import-PowerShellDataFile -LiteralPath $realCases).Cases | ForEach-Object {
                $_.Name = 'real: ' + $_.Name
                @{ Case = $_; Base = $RealRoot; Real = $true }
            })
    }
    foreach ($run in $runs) {
        $case = $run.Case
        if ($case.Name -notlike $Only) { continue }
        if ($case.OnlyOn -eq 'Windows' -and -not $onWindows) { Write-NotRun $case.Name 'Windows-only'; continue }
        if ($case.OnlyOn -eq 'Unix' -and $onWindows) { Write-NotRun $case.Name 'Unix-only'; continue }
        $base = $run.Base
        # The UNC root is the generated fixtures' root, seen through \\localhost\<drive>$.
        if ($case.Unc -and $run.Real) { Write-Result $case.Name @('Unc does not apply to real cases'); continue }
        if ($case.Unc) {
            if (-not $uncRoot) { Write-NotRun $case.Name 'UNC root \\localhost\<drive>$ not available'; continue }
            $base = $uncRoot
        }
        $result = Invoke-Case $case $base
        Write-Result $case.Name $result.Problems $result.Notes
    }
}
finally {
    try { & $runtimeFixtures -Root $FixtureRoot -Remove | ForEach-Object { Write-Output "warning: run-time fixture not undone: $_" } }
    catch { Write-Output "warning: run-time fixtures not undone: $($_.Exception.Message)" }
}

Write-Output ("{0} passed, {1} failed, {2} not run" -f $script:passed, $script:failed, $script:notRun)
if ($script:failed -gt 0) { exit 1 }
exit 0
