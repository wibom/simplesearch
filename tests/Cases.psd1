# Saved as UTF-8 WITH BOM: Windows PowerShell 5.1 reads a BOM-less file as ANSI and would garble non-ASCII names.
# Self-test case table. Paths are '/'-separated, relative to the fixture root (see New-Fixtures.ps1).
# Keys: Name, Root, Term, Include, Args (extra raw arguments), Hits, Skipped, Exit,
#       StdoutMatch (regex; replaces the Hits check), StderrMatch (regex, against all of stderr, summary line included),
#       ShowSkipped ($false: run a search without -ShowSkipped, which the runner otherwise adds; Skipped then gives only
#       the expected number of skipped items, checked against the summary line; a case's own Args may pass the switch),
#       OnlyOn ('Windows' or 'Unix'; skipped with a notice elsewhere), Unc ($true: root and paths via \\localhost\<drive>$),
#       HitOrSkippedUnder (directory: exactly one hit or skipped item under it, either way; the report notes which),
#       SkipReason (with HitOrSkippedUnder: the reason that item must carry when it is skipped),
#       Progress (@{ MinUpdates = n; FewerThan = n; Status = regex }: Write-Progress updates, seen by an extra in-process run;
#       the case must have no skipped items, which would print into the report),
#       Session (text typed after the tool and its Root/Term/Include in a PowerShell session, parsed by PowerShell
#       itself; run in a runspace instead of a child process. Not with Args. Stderr is not captured, so the
#       case must expect no skipped items and no error).
# Every case with Exit 0 or 1 also requires stderr to hold skipped items and the summary line only, the summary
# (last) exactly when something was skipped, its counts by reason matching the listed items.
# Fixtures a zip cannot hold (links, ACLs, attributes, long paths) come from New-RuntimeFixtures.ps1.
@{
    Cases = @(
        @{ Name = 'hit: file containing the term is listed'
            Root = 'basic'; Term = 'quick brown'; Hits = @('basic/hit.txt'); Skipped = @(); Exit = 0 }
        @{ Name = 'no hit: exit 1 and empty stdout'
            Root = 'basic'; Term = 'not present anywhere'; Hits = @(); Skipped = @(); Exit = 1 }
        @{ Name = 'nested: hits at every depth, non-hits left out'
            Root = 'nested'; Term = 'needle'
            Hits = @('nested/top.txt', 'nested/a/mid.txt', 'nested/a/b/c/deep.txt'); Skipped = @(); Exit = 0 }
        @{ Name = 'progress: a quick search shows no progress bar'
            Root = 'basic'; Term = 'quick brown'; Hits = @('basic/hit.txt'); Skipped = @(); Exit = 0
            Progress = @{ FewerThan = 1 } }
        @{ Name = 'progress: a long search shows a throttled files-scanned count via Write-Progress; stdout holds only hits'
            Root = 'progress'; Term = 'needle'; Hits = @('progress/f050.txt'); Skipped = @(); Exit = 0
            Progress = @{ MinUpdates = 1; FewerThan = 100; Status = '^Files scanned: \d+$' } }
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
        @{ Name = 'owner: ~$ owner files are neither searched nor reported'
            Root = 'owner'; Term = 'needle'; Hits = @('owner/report.txt'); Skipped = @(); Exit = 0 }
        @{ Name = 'links: symbolic links to directories are not followed, and are reported as skipped items'
            Root = 'links'; Term = 'needle'; Hits = @('links/real.txt'); Skipped = @('links/sub/loop', 'links/outside'); Exit = 0; StderrMatch = 'not followed' }
        @{ Name = 'skipped: an unreadable file is a skipped item on stderr and the search continues'
            OnlyOn = 'Unix'; Root = 'dangling'; Term = 'needle'; Hits = @('dangling/ok.txt'); Skipped = @('dangling/broken.txt'); Exit = 0 }
        @{ Name = 'hidden: dot-named (hidden) files and directories are searched'
            Root = 'hidden'; Term = 'needle'; Hits = @('hidden/.dotfile.txt', 'hidden/.dotdir/inner.txt'); Skipped = @(); Exit = 0 }
        @{ Name = 'include: only files whose names match a pattern are searched, at any depth, case ignored'
            Root = 'include'; Term = 'needle'; Include = @('*.sps', '*.txt')
            Hits = @('include/a.sps', 'include/b.txt', 'include/sub/d.SPS'); Skipped = @(); Exit = 0 }
        @{ Name = 'include: a pattern matches the whole file name, not part of it'
            Root = 'include'; Term = 'needle'; Include = @('txt'); Hits = @(); Skipped = @(); Exit = 1 }
        @{ Name = 'include: spaces around patterns are ignored'
            Root = 'include'; Term = 'needle'; Include = @(' c.log ', ' b.txt'); Hits = @('include/c.log', 'include/b.txt'); Skipped = @(); Exit = 0 }
        @{ Name = 'error: -Include without a pattern exits 2'
            Root = 'include'; Term = 'needle'; Include = @(' ', ''); Hits = @(); Skipped = @(); Exit = 2; StderrMatch = 'Include' }
        @{ Name = 'error: an invalid -Include pattern exits 2'
            Root = 'include'; Term = 'needle'; Include = @('[a'); Hits = @(); Skipped = @(); Exit = 2; StderrMatch = 'Include' }
        @{ Name = 'junctions: junctions are not followed, and are reported as skipped items'
            OnlyOn = 'Windows'; Root = 'junctions'; Term = 'needle'; Hits = @('junctions/real.txt'); Skipped = @('junctions/sub/loop', 'junctions/outside'); Exit = 0; StderrMatch = 'not followed' }
        @{ Name = 'attributes: hidden and system files and hidden directories are searched'
            OnlyOn = 'Windows'; Root = 'attrs'; Term = 'needle'
            Hits = @('attrs/hidden.txt', 'attrs/system.txt', 'attrs/both.txt', 'attrs/hiddendir/inner.txt'); Skipped = @(); Exit = 0 }
        @{ Name = 'denied: an access-denied file and directory are skipped items; the search continues'
            OnlyOn = 'Windows'; Root = 'denied'; Term = 'needle'
            Hits = @('denied/open.txt'); Skipped = @('denied/secret.txt', 'denied/locked'); Exit = 0; StderrMatch = 'access denied' }
        @{ Name = 'denied + include: non-matching files are not reported, an unlistable directory still is'
            OnlyOn = 'Windows'; Root = 'denied'; Term = 'needle'; Include = @('*.log'); Hits = @(); Skipped = @('denied/locked'); Exit = 1 }
        @{ Name = 'long path: a path over 260 characters is a hit or a skipped item; the search continues'
            OnlyOn = 'Windows'; Root = 'longpath'; Term = 'needle'; HitOrSkippedUnder = 'longpath/deep'; SkipReason = 'path too long'
            Hits = @('longpath/after.txt'); Skipped = @(); Exit = 0 }
        @{ Name = 'unc: a UNC search root works and hits are printed as UNC paths'
            OnlyOn = 'Windows'; Unc = $true; Root = 'basic'; Term = 'quick brown'; Hits = @('basic/hit.txt'); Skipped = @(); Exit = 0 }
        @{ Name = 'encodings: an upper-case Swedish term is found in Windows-1252, UTF-8 (with and without BOM), UTF-16 and UTF-32 files'
            Root = 'encodings'; Term = 'RÄKSMÖRGÅS'
            Hits = @('encodings/cp1252.txt', 'encodings/cp1252-late.txt', 'encodings/utf8.txt', 'encodings/utf8-bom.txt', 'encodings/utf16le.txt', 'encodings/utf16be.txt', 'encodings/utf32le.txt', 'encodings/utf32be.txt')
            Skipped = @(); Exit = 0 }
        @{ Name = 'encodings: a lower-case Swedish term is found in Windows-1252, UTF-8 (with and without BOM), UTF-16 and UTF-32 files'
            Root = 'encodings'; Term = 'åäö'
            Hits = @('encodings/cp1252.txt', 'encodings/cp1252-late.txt', 'encodings/utf8.txt', 'encodings/utf8-bom.txt', 'encodings/utf16le.txt', 'encodings/utf16be.txt', 'encodings/utf32le.txt', 'encodings/utf32be.txt')
            Skipped = @(); Exit = 0 }
        @{ Name = 'binary: a NUL byte in the first 8 KB without a BOM makes a skipped item, never a hit; a later NUL does not'
            Root = 'binary'; Term = 'needle'; Hits = @('binary/ok.txt', 'binary/nul-at-8192.txt')
            Skipped = @('binary/blob.bin', 'binary/nul-at-8191.txt', 'binary/utf16-no-bom.txt'); Exit = 0
            StderrMatch = '^(?:skipped file \(binary\): [^\n]*\n){3}simplesearch: 3 items not searched \(binary: 3\)$' }
        @{ Name = 'binary: -Include does not bypass binary detection'
            Root = 'binary'; Term = 'needle'; Include = @('*.bin'); Hits = @(); Skipped = @('binary/blob.bin'); Exit = 1 }
        @{ Name = 'binary: UTF-16 without a BOM is binary (documented limit)'
            Root = 'binary'; Term = 'needle'; Include = @('utf16-no-bom.txt'); Hits = @(); Skipped = @('binary/utf16-no-bom.txt'); Exit = 1
            StderrMatch = '^skipped file \(binary\): ' }
        @{ Name = 'lines: a term spanning two lines is not a hit, whatever the line ending'
            Root = 'lines'; Term = 'crossover'; Hits = @('lines/one.txt'); Skipped = @(); Exit = 0 }
        @{ Name = 'surrogate: a UTF-16 file holding a lone surrogate is still searched'
            Root = 'surrogate'; Term = 'needle'; Hits = @('surrogate/lone.txt'); Skipped = @(); Exit = 0 }
        @{ Name = 'nfd: a composed term finds decomposed (NFD) text, in text files and Word documents'
            Root = 'nfd'; Term = 'SMÖRGÅS'; Hits = @('nfd/decomposed.txt', 'nfd/decomposed.docx'); Skipped = @(); Exit = 0 }
        # The term below is decomposed: a + U+030A COMBINING RING ABOVE (keep it so when editing this file).
        @{ Name = 'nfd: a decomposed term finds composed text'
            Root = 'nfd'; Term = 'kåldolmar'; Hits = @('nfd/composed.txt'); Skipped = @(); Exit = 0 }
        @{ Name = 'word: a term in a body paragraph of a .docx is a hit'
            Root = 'word'; Term = 'some body text'; Hits = @('word/body.docx'); Skipped = @(); Exit = 0 }
        @{ Name = 'word: a term in a body paragraph of a .docm is a hit'
            Root = 'word'; Term = 'macro body'; Hits = @('word/macro.docm'); Skipped = @(); Exit = 0 }
        @{ Name = 'word: a term split across several runs is a hit'
            Root = 'word'; Term = 'split term'; Hits = @('word/split.docx'); Skipped = @(); Exit = 0 }
        @{ Name = 'word: a term spanning two paragraphs is not a hit'
            Root = 'word'; Term = 'crossover'; Hits = @(); Skipped = @(); Exit = 1 }
        @{ Name = 'word: a tab is text within the paragraph'
            Root = 'word'; Term = "tab`tstop and break"; Hits = @('word/tabs.docx'); Skipped = @(); Exit = 0 }
        @{ Name = 'word: a tab stop in the paragraph properties is not text'
            Root = 'word'; Term = "`ttab"; Hits = @(); Skipped = @(); Exit = 1 }
        @{ Name = 'word: words either side of a manual line break are not joined'
            Root = 'word'; Term = 'breakdance'; Hits = @(); Skipped = @(); Exit = 1 }
        @{ Name = 'word: words either side of a carriage return are not joined'
            Root = 'word'; Term = 'carriagereturn'; Hits = @(); Skipped = @(); Exit = 1 }
        @{ Name = 'word: a non-breaking hyphen is a hyphen'
            Root = 'word'; Term = 'e-mail'; Hits = @('word/tabs.docx'); Skipped = @(); Exit = 0 }
        @{ Name = 'word: the main part is found by content type, not by part name'
            Root = 'word'; Term = 'oddly placed'; Hits = @('word/odd.docx'); Skipped = @(); Exit = 0 }
        @{ Name = 'word: a part named like the main part but of another content type is not searched'
            Root = 'word'; Term = 'decoy body'; Hits = @(); Skipped = @(); Exit = 1 }
        @{ Name = 'word: unsearchable Word documents are skipped items; the search continues'
            Root = 'word-bad'; Term = 'needle'; Hits = @('word-bad/ok.docx')
            Skipped = @('word-bad/old.doc', 'word-bad/encrypted.docx', 'word-bad/corrupt.docx', 'word-bad/notword.docx', 'word-bad/malformed.docx', 'word-bad/dtd.docx'); Exit = 0 }
        @{ Name = 'word: a legacy .doc is skipped as such'
            Root = 'word-bad'; Term = 'needle'; Include = @('old.doc'); Hits = @(); Skipped = @('word-bad/old.doc'); Exit = 1
            StderrMatch = '^skipped file \(legacy \.doc format, not supported\): ' }
        @{ Name = 'word: an encrypted .docx (OLE container) is skipped as such'
            Root = 'word-bad'; Term = 'needle'; Include = @('encrypted.docx'); Hits = @(); Skipped = @('word-bad/encrypted.docx'); Exit = 1
            StderrMatch = '^skipped file \(encrypted, or in legacy \.doc format\): ' }
        @{ Name = 'word: not a zip, no Word package, malformed XML or a DTD: skipped as not a valid Word document'
            Root = 'word-bad'; Term = 'needle'; Include = @('corrupt.docx', 'notword.docx', 'malformed.docx', 'dtd.docx'); Hits = @()
            Skipped = @('word-bad/corrupt.docx', 'word-bad/notword.docx', 'word-bad/malformed.docx', 'word-bad/dtd.docx'); Exit = 1
            StderrMatch = '^(?:skipped file \(not a valid Word document\): [^\n]*\n){4}simplesearch: 4 items not searched \(not a valid Word document: 4\)$' }
        @{ Name = 'summary: without -ShowSkipped, skipped items are not listed; one line counts them by reason, most first'
            Root = 'word-bad'; Term = 'needle'; ShowSkipped = $false; Hits = @('word-bad/ok.docx')
            Skipped = @('word-bad/old.doc', 'word-bad/encrypted.docx', 'word-bad/corrupt.docx', 'word-bad/notword.docx', 'word-bad/malformed.docx', 'word-bad/dtd.docx'); Exit = 0
            StderrMatch = '^simplesearch: 6 items not searched \(not a valid Word document: 4; encrypted, or in legacy \.doc format: 1; legacy \.doc format, not supported: 1\); add -ShowSkipped to list them$' }
        @{ Name = 'summary: one skipped item is counted as one item'
            Root = 'binary'; Term = 'needle'; Include = @('*.bin'); ShowSkipped = $false; Hits = @(); Skipped = @('binary/blob.bin'); Exit = 1
            StderrMatch = '^simplesearch: 1 item not searched \(binary: 1\); add -ShowSkipped to list them$' }
        @{ Name = 'summary: without -ShowSkipped and nothing skipped, stderr is empty'
            Root = 'basic'; Term = 'quick brown'; ShowSkipped = $false; Hits = @('basic/hit.txt'); Skipped = @(); Exit = 0; StderrMatch = '^$' }
        @{ Name = 'word: a term only in a header, footer, footnote, endnote or comment is a hit'
            Root = 'word-parts'; Term = 'needle'
            Hits = @('word-parts/header.docx', 'word-parts/footer.docx', 'word-parts/footnotes.docx', 'word-parts/endnotes.docx', 'word-parts/comments.docx')
            Skipped = @(); Exit = 0 }
        @{ Name = 'word: a term only in a text box is a hit'
            Root = 'word-parts'; Term = 'boxed words'; Hits = @('word-parts/textbox.docx'); Skipped = @(); Exit = 0 }
        @{ Name = 'word: text-box text joined with its host paragraph text is not a hit'
            Root = 'word-parts'; Term = 'start boxed'; Hits = @(); Skipped = @(); Exit = 1 }
        @{ Name = 'word: a host paragraph is whole around its text box'
            Root = 'word-parts'; Term = 'host start and host end'; Hits = @('word-parts/textbox.docx'); Skipped = @(); Exit = 0 }
        @{ Name = 'word: a field code (complex or simple field instruction) is not a hit'
            Root = 'word-parts'; Term = 'HYPERLINK'; Hits = @(); Skipped = @(); Exit = 1 }
        @{ Name = 'word: the displayed result of a field is a hit'
            Root = 'word-parts'; Term = 'link text'; Hits = @('word-parts/field.docx'); Skipped = @(); Exit = 0 }
        @{ Name = 'word: a term only in the title, subject, author or keywords property is a hit'
            Root = 'word-props'; Term = 'needle'
            Hits = @('word-props/title.docx', 'word-props/subject.docx', 'word-props/author.docx', 'word-props/keywords.docx', 'word-props/keywords-lang.docx')
            Skipped = @(); Exit = 0 }
        @{ Name = 'word: language-tagged keyword values joined together are not a hit'
            Root = 'word-props'; Term = 'hayneedle'; Hits = @(); Skipped = @(); Exit = 1 }
        @{ Name = 'word: other document properties (e.g. last modified by) are not searched'
            Root = 'word-props'; Term = 'Someone Else'; Hits = @(); Skipped = @(); Exit = 1 }
        @{ Name = 'word: a Strict-namespace document body is searched'
            Root = 'word-strict'; Term = 'strict body'; Hits = @('word-strict/strict.docx'); Skipped = @(); Exit = 0 }
        @{ Name = 'word: a Strict-namespace document header is searched'
            Root = 'word-strict'; Term = 'strict header'; Hits = @('word-strict/strict.docx'); Skipped = @(); Exit = 0 }
        @{ Name = 'tracked: a term only in deleted tracked text is a hit'
            Root = 'word-tracked'; Term = 'hidden plan'; Hits = @('word-tracked/deleted.docx'); Skipped = @(); Exit = 0 }
        @{ Name = 'tracked: a term only in inserted tracked text is a hit'
            Root = 'word-tracked'; Term = 'added plan'; Hits = @('word-tracked/inserted.docx'); Skipped = @(); Exit = 0 }
        @{ Name = 'tracked: a paragraph without its deleted text, or without its inserted text, is a hit'
            Root = 'word-tracked'; Term = 'the plan'; Hits = @('word-tracked/deleted.docx', 'word-tracked/inserted.docx'); Skipped = @(); Exit = 0 }
        @{ Name = 'tracked: deleted text joined with the adjacent inserted text is not a hit'
            Root = 'word-tracked'; Term = 'catdog'; Hits = @(); Skipped = @(); Exit = 1 }
        @{ Name = 'tracked: the old word of a replacement is a hit in the paragraph as it was before'
            Root = 'word-tracked'; Term = 'a cat house'; Hits = @('word-tracked/replaced.docx'); Skipped = @(); Exit = 0 }
        @{ Name = 'tracked: the new word of a replacement is a hit in the paragraph as it is now'
            Root = 'word-tracked'; Term = 'a dog house'; Hits = @('word-tracked/replaced.docx'); Skipped = @(); Exit = 0 }
        @{ Name = 'tracked: moved text is a hit where it was moved from'
            Root = 'word-tracked'; Term = 'beta alpha gamma'; Hits = @('word-tracked/moved.docx'); Skipped = @(); Exit = 0 }
        @{ Name = 'tracked: moved text on both sides joined together is not a hit'
            Root = 'word-tracked'; Term = 'alpha beta alpha'; Hits = @(); Skipped = @(); Exit = 1 }
        @{ Name = 'tracked: deleted text joined with adjacent text inserted and then deleted is not a hit'
            Root = 'word-tracked'; Term = 'redblue'; Hits = @(); Skipped = @(); Exit = 1 }
        @{ Name = 'tracked: a paragraph as it was before is whole around text inserted and then deleted'
            Root = 'word-tracked'; Term = 'a red car'; Hits = @('word-tracked/insdel.docx'); Skipped = @(); Exit = 0 }
        @{ Name = 'tracked: the code of a deleted field is not a hit'
            Root = 'word-tracked'; Term = 'HYPERLINK'; Hits = @(); Skipped = @(); Exit = 1 }
        @{ Name = 'tracked: the displayed result of a deleted field is a hit'
            Root = 'word-tracked'; Term = 'old link text'; Hits = @('word-tracked/delfield.docx'); Skipped = @(); Exit = 0 }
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
        @{ Name = 'error: -Include with no value exits 2'
            Root = 'basic'; Term = 'quick'; Args = @('-Include'); Hits = @(); Skipped = @(); Exit = 2; StderrMatch = 'Include' }
        @{ Name = 'error: -Path with no value exits 2'
            Args = @('-Path'); Hits = @(); Skipped = @(); Exit = 2; StderrMatch = 'Path' }
        @{ Name = 'error: a parameter given twice exits 2'
            Args = @('-Term', 'quick', 'somewhere', '-term', 'brown'); Hits = @(); Skipped = @(); Exit = 2; StderrMatch = 'Term' }
        @{ Name = 'named: in a PowerShell session, -Term:-Path searches for the text -Path'
            Root = 'param-terms'; Session = '-Term:-Path'; Hits = @('param-terms/path.txt'); Skipped = @(); Exit = 0 }
        @{ Name = 'named: after --, every argument is a value: -- -Path searches for the text -Path'
            Root = 'param-terms'; Args = @('--', '-Path'); Hits = @('param-terms/path.txt'); Skipped = @(); Exit = 0 }
        @{ Name = 'named: after --, -Include is a search term, not a parameter'
            Root = 'param-terms'; Args = @('--', '-Include'); Hits = @('param-terms/include.txt'); Skipped = @(); Exit = 0 }
        @{ Name = 'named: a lone -- as the last argument is the search term'
            Root = 'param-terms'; Args = @('--'); Hits = @('param-terms/dashes.txt'); Skipped = @(); Exit = 0 }
        @{ Name = 'named: -- given as the value of -Term is the search term'
            Root = 'param-terms'; Args = @('-Term', '--'); Hits = @('param-terms/dashes.txt'); Skipped = @(); Exit = 0 }
        @{ Name = 'error: an extra argument after -- exits 2'
            Root = 'param-terms'; Args = @('--', '-Path', 'extra'); Hits = @(); Skipped = @(); Exit = 2; StderrMatch = 'extra' }
        @{ Name = 'named: -Term by name, parameter names in any letter case, -Name:value form'
            Root = 'include'; Args = @('-term', 'needle', '-INCLUDE:*.log'); Hits = @('include/c.log'); Skipped = @(); Exit = 0 }
        # Through -File the colon is lost (ADR-0002): the value then arrives as an extra argument.
        @{ Name = 'error: -ShowSkipped with a value exits 2'
            Root = 'basic'; Term = 'quick'; ShowSkipped = $false; Args = @('-ShowSkipped:yes'); Hits = @(); Skipped = @(); Exit = 2; StderrMatch = 'ShowSkipped takes no value|unexpected argument\(s\): yes' }
        @{ Name = 'error: -ShowSkipped combined with -Version exits 2'
            Args = @('-ShowSkipped', '-Version'); Hits = @(); Skipped = @(); Exit = 2; StderrMatch = 'Version' }
        @{ Name = 'named: -ShowSkipped in any letter case lists skipped items'
            Root = 'binary'; Term = 'needle'; Include = @('*.bin'); ShowSkipped = $false; Args = @('-showSKIPPED'); Hits = @(); Skipped = @('binary/blob.bin'); Exit = 1 }
        @{ Name = 'version: -Version prints the tool version'
            Args = @('-Version'); Skipped = @(); Exit = 0; StdoutMatch = '^simplesearch \d+\.\d+\.\d+$' }
    )
}
