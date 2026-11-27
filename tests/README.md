# Tests

One seam: the command line. `Invoke-SelfTest.ps1` regenerates the fixture search roots (`New-Fixtures.ps1`), runs `simplesearch.ps1` as a child PowerShell process for every case in `Cases.psd1`, and prints one PASS/FAIL line per case plus a summary. Exit 0 = all pass. See ADR-0001.

## Docker loop (Mac, pwsh 7, arm64)

From the repo root:

```sh
docker run --rm -v "$PWD:/src:ro" -w /src mcr.microsoft.com/powershell:7.5-azurelinux-3.0-arm64 pwsh -NoProfile -File tests/Invoke-SelfTest.ps1
```

The repo is mounted read-only; fixtures are written to the container's temp directory.

## Adding a case

Add a fixture in `New-Fixtures.ps1` (its own top-level directory = its own search root) and a row in `Cases.psd1`. Expected hits and skipped items are `/`-separated paths relative to the fixture root; hits are compared order-insensitively, duplicates fail.

Test scripts must stay Windows PowerShell 5.1-compatible: they also run on Windows via the self-test bundle.
