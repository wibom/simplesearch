<#
.SYNOPSIS
    Builds the paste-able self-test bundle: dist/simplesearch-selftest.ps1.
.DESCRIPTION
    Stages the tool, the self-test runner, the case table, the fixture generators and, when tests/fixtures/real
    holds a Cases.psd1, the real Word samples with their cases; zips them and embeds the zip as base64 in a small,
    readable bootstrap script. The fixtures are generated on the machine under test (shipping them prebuilt would
    not fit the ~200 KB paste budget beside the real samples). The bundle is ASCII only, so pasting it into Notepad
    cannot change the embedded bytes; the report's SHA-256 then proves which tool ran. Prints the tool's expected
    SHA-256 and the bundle size. See ADR-0001.
    Run in the Docker container (see tests/README.md).
#>
[CmdletBinding()]
param(
    [string]$OutFile = (Join-Path (Join-Path (Split-Path -Parent $PSScriptRoot) 'dist') 'simplesearch-selftest.ps1')
)

$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.IO.Compression.FileSystem

$repo = Split-Path -Parent $PSScriptRoot
$tool = Join-Path $repo 'simplesearch.ps1'
$tests = Join-Path $repo 'tests'

$work = Join-Path ([IO.Path]::GetTempPath()) ('simplesearch-build-' + [guid]::NewGuid().ToString('N'))
$stage = Join-Path $work 'stage'
$stageTests = Join-Path $stage 'tests'
try {
    [void][IO.Directory]::CreateDirectory($stageTests)
    Copy-Item -LiteralPath $tool -Destination $stage
    Copy-Item -LiteralPath (Join-Path $tests 'Invoke-SelfTest.ps1') -Destination $stageTests
    Copy-Item -LiteralPath (Join-Path $tests 'Cases.psd1') -Destination $stageTests
    Copy-Item -LiteralPath (Join-Path $tests 'New-RuntimeFixtures.ps1') -Destination $stageTests
    Copy-Item -LiteralPath (Join-Path $tests 'New-Fixtures.ps1') -Destination $stageTests

    # Real samples, at the runner's default -RealRoot (tests/fixtures/real); Word owner files and dot files left out.
    $real = Join-Path (Join-Path $tests 'fixtures') 'real'
    $realNote = 'none (no tests/fixtures/real/Cases.psd1)'
    if (Test-Path -LiteralPath (Join-Path $real 'Cases.psd1') -PathType Leaf) {
        $realFiles = @(Get-ChildItem -LiteralPath $real -Recurse -File | Where-Object { $_.Name -notlike '~$*' -and $_.Name -notlike '.*' })
        foreach ($file in $realFiles) {
            $target = Join-Path (Join-Path (Join-Path $stageTests 'fixtures') 'real') $file.FullName.Substring($real.Length + 1)
            [void][IO.Directory]::CreateDirectory((Split-Path -Parent $target))
            Copy-Item -LiteralPath $file.FullName -Destination $target
        }
        $realNote = '{0} file(s) incl. Cases.psd1' -f $realFiles.Count
    }

    $zip = Join-Path $work 'payload.zip'
    [IO.Compression.ZipFile]::CreateFromDirectory($stage, $zip, [IO.Compression.CompressionLevel]::Optimal, $false)
    $payloadSha = (Get-FileHash -LiteralPath $zip -Algorithm SHA256).Hash
    $base64 = [Convert]::ToBase64String([IO.File]::ReadAllBytes($zip))
    $wrapped = ([regex]::Matches($base64, '.{1,76}') | ForEach-Object { $_.Value }) -join "`r`n"
}
finally {
    Remove-Item -LiteralPath $work -Recurse -Force -ErrorAction SilentlyContinue
}

$sha = (Get-FileHash -LiteralPath $tool -Algorithm SHA256).Hash
$version = (& $tool -Version) -replace '^simplesearch ', ''
$built = (Get-Date).ToUniversalTime().ToString('yyyy-MM-dd HH:mm') + ' UTC'

$bundle = @"
<#
    simplesearch self-test bundle
    tool $version, built $built
    expected tool SHA-256: $sha
    expected payload SHA-256: $payloadSha

    Run under Windows PowerShell 5.1, from a console (not the ISE):
        powershell -NoProfile -File .\simplesearch-selftest.ps1
    It extracts the tool and the self-test to a temporary directory, generates the fixtures there,
    runs every case, then removes the directory. Paste the whole output back.
#>
`$ErrorActionPreference = 'Stop'

`$payload = @'
$wrapped
'@

`$work = Join-Path ([IO.Path]::GetTempPath()) ('simplesearch-selftest-' + [guid]::NewGuid().ToString('N'))
`$exitCode = 1
try {
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    [void][IO.Directory]::CreateDirectory(`$work)
    `$zip = Join-Path `$work 'payload.zip'
    [IO.File]::WriteAllBytes(`$zip, [Convert]::FromBase64String((`$payload -replace '\s', '')))
    `$root = Join-Path `$work 'bundle'
    [IO.Compression.ZipFile]::ExtractToDirectory(`$zip, `$root)
    # The payload's hash is taken from the bytes that run, so a stale or damaged paste shows in the report.
    `$bundle = 'built $built, payload SHA-256 ' + (Get-FileHash -LiteralPath `$zip -Algorithm SHA256).Hash
    & (Join-Path (Join-Path `$root 'tests') 'Invoke-SelfTest.ps1') -FixtureRoot (Join-Path `$root 'fixtures') -Bundle `$bundle
    `$exitCode = `$LASTEXITCODE
}
finally {
    Remove-Item -LiteralPath `$work -Recurse -Force -ErrorAction SilentlyContinue
    if (Test-Path -LiteralPath `$work) { Write-Output "warning: could not remove `$work" }
}
exit `$exitCode
"@

$outDir = Split-Path -Parent $OutFile
[void][IO.Directory]::CreateDirectory($outDir)
[IO.File]::WriteAllText($OutFile, ($bundle -replace "`r?`n", "`r`n"), (New-Object System.Text.ASCIIEncoding))

$size = (Get-Item -LiteralPath $OutFile).Length
if ($size -gt 200KB) { Write-Warning ('bundle is {0:N0} KB, over the ~200 KB paste budget' -f ($size / 1KB)) }
Write-Output ('bundle:  {0} ({1:N1} KB)' -f $OutFile, ($size / 1KB))
Write-Output ('tool:    simplesearch {0}' -f $version)
Write-Output ('sha256:  {0}' -f $sha)
Write-Output ('built:   {0}' -f $built)
Write-Output ('payload: {0}' -f $payloadSha)
Write-Output ('real:    {0}' -f $realNote)
