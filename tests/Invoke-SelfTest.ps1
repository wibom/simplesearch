<#
.SYNOPSIS
    Self-test runner for simplesearch: runs the case table against a freshly generated fixture search root.
.DESCRIPTION
    Framework-free (no Pester). Runs the tool as a real command (a child PowerShell process, the same
    edition as this one) and compares only external behaviour: hits on stdout (order-insensitive),
    skipped items on stderr, and the exit code. Must stay Windows PowerShell 5.1-compatible.
    Exit code: 0 when every case passes, 1 otherwise.
#>
[CmdletBinding()]
param(
    [string]$Tool = (Join-Path (Split-Path -Parent $PSScriptRoot) 'simplesearch.ps1'),
    [string]$Cases = (Join-Path $PSScriptRoot 'Cases.psd1'),
    [string]$FixtureRoot = (Join-Path ([IO.Path]::GetTempPath()) 'simplesearch-fixtures')
)

$ErrorActionPreference = 'Stop'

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

function Invoke-Tool([string[]]$Arguments) {
    $psi = New-Object System.Diagnostics.ProcessStartInfo
    $psi.FileName = [Diagnostics.Process]::GetCurrentProcess().MainModule.FileName
    $all = @('-NoProfile', '-NonInteractive', '-File', $Tool) + $Arguments
    $psi.Arguments = ($all | ForEach-Object { ConvertTo-CommandLineArgument $_ }) -join ' '
    $psi.UseShellExecute = $false
    $psi.RedirectStandardOutput = $true
    $psi.RedirectStandardError = $true
    $psi.StandardOutputEncoding = New-Object System.Text.UTF8Encoding($false)
    $psi.StandardErrorEncoding = New-Object System.Text.UTF8Encoding($false)
    $p = [Diagnostics.Process]::Start($psi)
    $out = $p.StandardOutput.ReadToEndAsync()
    $err = $p.StandardError.ReadToEndAsync()
    $p.WaitForExit()
    New-Object psobject -Property @{
        Stdout   = @($out.Result -split '\r?\n' | Where-Object { $_ -ne '' })
        Stderr   = @($err.Result -split '\r?\n' | Where-Object { $_ -ne '' })
        ExitCode = $p.ExitCode
    }
}

# Case paths are written with '/'; turn them into full paths under the fixture root.
function Resolve-FixturePath([string]$Relative) {
    $full = $FixtureRoot
    foreach ($part in ($Relative -split '/')) { if ($part) { $full = Join-Path $full $part } }
    return $full
}

function Format-Items([string[]]$Items) {
    if (-not $Items -or $Items.Count -eq 0) { return '(none)' }
    return ($Items -join ' | ')
}

# Sorted, duplicate-preserving comparison: a hit listed twice must fail.
function Test-SameItems([string[]]$Expected, [string[]]$Actual) {
    $e = @($Expected | Sort-Object)
    $a = @($Actual | Sort-Object)
    if ($e.Count -ne $a.Count) { return $false }
    for ($i = 0; $i -lt $e.Count; $i++) { if ($e[$i] -cne $a[$i]) { return $false } }
    return $true
}

# Static check: the tool must parse, and (when the parser knows them) use no PowerShell 7-only syntax.
function Test-ToolSyntax {
    $tokens = $null; $errors = $null
    $ast = [System.Management.Automation.Language.Parser]::ParseFile($Tool, [ref]$tokens, [ref]$errors)
    $problems = @($errors | ForEach-Object { "parse error line $($_.Extent.StartLineNumber): $($_.Message)" })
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

Write-Output 'simplesearch self-test'
Write-Output ("PowerShell {0} ({1}) on {2}" -f $PSVersionTable.PSVersion, $PSVersionTable.PSEdition, [Environment]::OSVersion.VersionString)

& (Join-Path $PSScriptRoot 'New-Fixtures.ps1') -Root $FixtureRoot

$script:passed = 0
$script:failed = 0

# One PASS/FAIL line per case; on failure, one indented line per problem (expected vs actual).
function Write-Result([string]$Name, [string[]]$Problems) {
    if (-not $Problems -or $Problems.Count -eq 0) { $script:passed++; Write-Output "PASS  $Name"; return }
    $script:failed++
    Write-Output "FAIL  $Name"
    $Problems | ForEach-Object { Write-Output "        $_" }
}

Write-Result 'tool uses Windows PowerShell 5.1 syntax only' @(Test-ToolSyntax)

foreach ($case in (Import-PowerShellDataFile -LiteralPath $Cases).Cases) {
    $toolArgs = @()
    if ($case.ContainsKey('Root')) { $toolArgs += Resolve-FixturePath $case.Root }
    if ($case.ContainsKey('Term')) { $toolArgs += $case.Term }
    if ($case.ContainsKey('Include')) { $toolArgs += '-Include'; $toolArgs += ($case.Include -join ',') }
    if ($case.ContainsKey('Args')) { $toolArgs += $case.Args }

    $r = Invoke-Tool $toolArgs
    $why = @()

    if ($r.ExitCode -ne $case.Exit) { $why += "exit: expected $($case.Exit), actual $($r.ExitCode)" }

    if ($case.ContainsKey('StdoutMatch')) {
        if (($r.Stdout -join "`n") -notmatch $case.StdoutMatch) {
            $why += "stdout: expected /$($case.StdoutMatch)/, actual $(Format-Items $r.Stdout)"
        }
    }
    else {
        $expectedHits = @($case.Hits | ForEach-Object { Resolve-FixturePath $_ })
        if (-not (Test-SameItems $expectedHits $r.Stdout)) {
            $why += "hits: expected $(Format-Items $expectedHits), actual $(Format-Items $r.Stdout)"
        }
    }

    # Skipped items: 'skipped <file|directory> (<reason>): <full path>'
    $actualSkipped = @($r.Stderr | ForEach-Object { if ($_ -match '^skipped (file|directory) \([^)]*\): (.*)$') { $Matches[2] } })
    $expectedSkipped = @($case.Skipped | ForEach-Object { Resolve-FixturePath $_ })
    if (-not (Test-SameItems $expectedSkipped $actualSkipped)) {
        $why += "skipped: expected $(Format-Items $expectedSkipped), actual $(Format-Items $actualSkipped)"
    }

    if ($case.ContainsKey('StderrMatch') -and (($r.Stderr -join "`n") -notmatch $case.StderrMatch)) {
        $why += "stderr: expected /$($case.StderrMatch)/, actual $(Format-Items $r.Stderr)"
    }

    Write-Result $case.Name $why
}

Write-Output ("{0} passed, {1} failed" -f $script:passed, $script:failed)
if ($script:failed -gt 0) { exit 1 }
exit 0
