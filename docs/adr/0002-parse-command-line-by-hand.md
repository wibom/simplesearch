# Parse the command line by hand, without a param() block

Every bad command line must exit 2 (error), never 1 (no hit). PowerShell's own binder can't promise that: a binding error (e.g. `-Path` with no value) fails before the script runs, and `powershell -File` then exits 1. And in a non-advanced script every declared parameter is positional, so adding `-Include` would let a stray third argument (an unquoted two-word search term) silently become an `-Include` pattern. So `simplesearch.ps1` has no `param()` block and parses `$args` itself (`Read-Arguments`): `-Path`/`-Term` by name or position, `-Include`, `-Version`, exact names in any letter case, also as `-Name:value`. The cost is that `Get-Help` shows no SYNTAX/PARAMETERS sections (the parameters are described in the help text instead) and there is no tab completion of parameter names. A search term that is exactly a parameter name has to be passed as `-Term:-Path`.

## Considered Options

- Keep `param()` and read only `-Include` from `$args`: `-Path` with no value would still exit 1.
- A positional "sink" parameter before `-Include` to catch stray arguments: keeps `Get-Help`, but shows an odd parameter, and the binder edges stay.
- Advanced script (`[CmdletBinding()]`, `[Parameter(Position=…)]`): clean help, but unknown parameters and extra arguments exit 1.
