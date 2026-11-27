# Test on pwsh 7 in Docker, verify on Windows PowerShell 5.1 by hand

Prod is Windows PowerShell 5.1 on .NET Framework in an airgapped environment, but development happens on an Apple Silicon Mac where Docker can only run Linux, so the automated test loop runs the tool under `pwsh` 7 (.NET) in a Linux container. Runtime differences (e.g. culture-aware string comparison, path length and junction semantics; Windows-1252 is not one of them, since pwsh 7 registers code pages at start-up, see docs/research/prior-art-and-formats.md) are covered by a manual loop: a build step produces one paste-able self-test bundle (tool + base64 fixture generators + cases, plus the local real Word samples when present; fixtures are generated on the server, since prebuilt ones would not fit the ~200 KB paste budget beside the samples; until #9 the bundle shipped prebuilt fixtures) that the user pastes into a similar Windows server, runs, and reports back; the report carries the tool's SHA-256 so a stale paste is caught.

## Considered Options

- Windows 11 ARM VM (UTM) locally: real 5.1, but heavier setup; deferred, may be added later as an acceptance gate.
- Windows containers: impossible on macOS.
