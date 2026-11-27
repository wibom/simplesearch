# Saved as UTF-8 WITH BOM: Windows PowerShell 5.1 reads a BOM-less file as ANSI and would garble non-ASCII names.
# Self-test case table. Paths are '/'-separated, relative to the fixture root (see New-Fixtures.ps1).
# Keys: Name, Root, Term, Include, Args (extra raw arguments), Hits, Skipped, Exit,
#       StdoutMatch (regex; replaces the Hits check), StderrMatch (regex).
@{
    Cases = @(
        @{ Name = 'hit: file containing the term is listed'
            Root = 'basic'; Term = 'quick brown'; Hits = @('basic/hit.txt'); Skipped = @(); Exit = 0 }
        @{ Name = 'no hit: exit 1 and empty stdout'
            Root = 'basic'; Term = 'not present anywhere'; Hits = @(); Skipped = @(); Exit = 1 }
        @{ Name = 'nested: hits at every depth, non-hits left out'
            Root = 'nested'; Term = 'needle'
            Hits = @('nested/top.txt', 'nested/a/mid.txt', 'nested/a/b/c/deep.txt'); Skipped = @(); Exit = 0 }
        @{ Name = 'once: a file with many occurrences is listed once'
            Root = 'repeat'; Term = 'needle'; Hits = @('repeat/many.txt'); Skipped = @(); Exit = 0 }
        @{ Name = 'case: letter case of the term is ignored'
            Root = 'basic'; Term = 'QUICK Brown'; Hits = @('basic/hit.txt'); Skipped = @(); Exit = 0 }
        @{ Name = 'literal: regex metacharacters are not a pattern'
            Root = 'literal'; Term = 'a.c*(x)'; Hits = @('literal/regex.txt'); Skipped = @(); Exit = 0 }
        @{ Name = 'literal: wildcard metacharacters are not a pattern'
            Root = 'literal'; Term = '[ab]?'; Hits = @('literal/wildcard.txt'); Skipped = @(); Exit = 0 }
        @{ Name = 'unicode name: a hit with Swedish letters in its file name is printed intact'
            Root = 'unicode-name'; Term = 'needle'; Hits = @('unicode-name/räksmörgås.txt'); Skipped = @(); Exit = 0 }
        @{ Name = 'error: missing search root exits 2 with a message'
            Root = 'does-not-exist'; Term = 'needle'; Hits = @(); Skipped = @(); Exit = 2; StderrMatch = 'search root' }
        @{ Name = 'error: empty search term exits 2 with a message'
            Root = 'basic'; Term = ''; Hits = @(); Skipped = @(); Exit = 2; StderrMatch = 'search term' }
        @{ Name = 'error: unknown parameter exits 2'
            Root = 'basic'; Term = 'quick'; Args = @('-Bogus'); Hits = @(); Skipped = @(); Exit = 2; StderrMatch = 'Bogus' }
        @{ Name = 'error: extra positional argument exits 2'
            Root = 'basic'; Term = 'quick'; Args = @('extra'); Hits = @(); Skipped = @(); Exit = 2; StderrMatch = 'extra' }
        @{ Name = 'error: -Version combined with a search exits 2'
            Root = 'basic'; Term = 'quick'; Args = @('-Version'); Hits = @(); Skipped = @(); Exit = 2; StderrMatch = 'Version' }
        @{ Name = 'version: -Version prints the tool version'
            Args = @('-Version'); Skipped = @(); Exit = 0; StdoutMatch = '^simplesearch \d+\.\d+\.\d+$' }
    )
}
