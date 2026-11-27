# simplesearch

A portable, single-file command-line tool that lists which files under a directory contain a given piece of text, including inside Word documents.

## Language

**Search root**:
The directory whose contents (recursively) are searched.
_Avoid_: Path, folder, dir, target

**Search term**:
The literal text being looked for; letter case is ignored.
_Avoid_: Pattern, query, regex, keyword

**Line**:
The unit a search term must fall entirely within: a text line in a text file, a paragraph in a Word document.
_Avoid_: Row, record

**Hit**:
A file containing the search term within at least one line. The tool's output is the list of hits.
_Avoid_: Match, result, find

**Text file**:
Any file that is not a Word document and does not look binary.
_Avoid_: Plain file, ASCII file

**Word document**:
A `.docx` file. All of its text counts: body, headers, footers, footnotes, endnotes, comments and text boxes.
_Avoid_: Doc, Word file

**Skipped file**:
A file under the search root that was not searched (binary, unsupported format such as legacy `.doc`, or unreadable). Reported apart from hits, never as one.
_Avoid_: Error, ignored file
