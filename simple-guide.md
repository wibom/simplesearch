# simplesearch: a simple guide

simplesearch finds every file in a folder (and all folders inside it) that contains a word or phrase,
including inside Word documents. It lists where those files are. It only reads; it never changes a file.

This guide is for anyone who has never used PowerShell. All the details are in the [README](README.md).
The *maintainer* is the colleague who keeps the shared copy of the tool on the server.

> [!TIP]
> **Reading this file.** It is written in Markdown, a plain-text format that looks best on GitHub: open
> <https://github.com/wibom/simplesearch/blob/main/simple-guide.md> on a computer with internet, or ask
> the maintainer for a printed copy. In Notepad you see some marks instead: a line starting with `#` is a
> heading, text between `**` is bold, and text between `` ` `` marks (or between lines of three of
> them) is what you type in PowerShell, without the marks.

## Get started (for the maintainer)

**Already set up? Skip to [Using it](#using-it).**

The tool is one file, `simplesearch.ps1`, and it works from any folder. A good place is a `Tools` folder at
the top of the drive where the team keeps its work files, for example `D:\Tools`. If the server has only a
C: drive, use `C:\Tools`. Avoid Downloads, the Desktop and Program Files (Program Files needs
administrator rights to change).

1. On your own computer, open the latest release: <https://github.com/wibom/simplesearch/releases/latest>.
   - Scroll down to **Assets** and click `simplesearch.ps1` to download it (not the "Source code" files).
     If the browser warns about the file, choose **Keep**.
   - Note the SHA-256 shown on the page; you need it in step 3.
   - Open your Downloads folder, right-click `simplesearch.ps1` and choose **Open with > Notepad**.
   - Press **Ctrl+A** (select all), then **Ctrl+C** (copy).
2. On the server, open Notepad and paste (**Ctrl+V**). Choose **File > Save As**, go to the `Tools`
   folder, set **Save as type** to **All files**, and name it `simplesearch.ps1`.
3. Check the copy: open PowerShell in the `Tools` folder (see [Using it](#using-it)) and run the line
   below. The long code it shows must be the same as the SHA-256 on the release page (capital or small
   letters do not matter).
   ```
   Get-FileHash D:\Tools\simplesearch.ps1
   ```
4. Try it: this search should find the tool itself.
   ```
   .\simplesearch.ps1 D:\Tools "simplesearch"
   ```
5. Tell your colleagues where the tool is, and give them this guide (save it beside the tool, or
   print it).

To update, replace the file the same way. `.\simplesearch.ps1 -Version` shows which version is there.
If you copied the file in as a file instead of pasting it, Windows may block it; unblock it with
`Unblock-File D:\Tools\simplesearch.ps1`.

## Using it

The tool is in a shared folder on the server (for example `D:\Tools`). Ask the maintainer if you are not
sure where.

**Open PowerShell in the tool's folder.** The easiest way: open the folder in File Explorer, click the
address bar at the top, type `powershell` and press Enter. A PowerShell window opens, already in that folder.

Or: click Start, type `PowerShell` and choose **Windows PowerShell** (not "ISE"). Then go to the tool's
folder with `cd` (put quotes around a folder name with spaces):

```
cd D:\Tools
```

**Search.** Type the tool's name, the folder to search, and what to look for, then press Enter:

```
.\simplesearch.ps1 D:\Projects "quick brown"
```

Every file that contains "quick brown" is listed, one per line. The `.\` at the start means "the file
in this folder"; PowerShell needs it. Put quotes around the words you look for when they include a
space; a single word needs none:

```
.\simplesearch.ps1 D:\Projects brown
```

## Examples

Search a folder whose name has spaces: put it in quotes.
```
.\simplesearch.ps1 "D:\My Projects" "quick brown"
```

Search a folder on another computer (a network folder).
```
.\simplesearch.ps1 \\server\share\project "quick brown"
```

Search only some kinds of file, here Word documents and text files. Separate them with commas.
```
.\simplesearch.ps1 D:\Projects "quick brown" -Include *.docx,*.txt
```

Save the list to a file (in the folder PowerShell is in), then open it in Notepad.
```
.\simplesearch.ps1 D:\Projects "quick brown" | Out-File found.txt
notepad found.txt
```

See which files could not be searched, one per line (normally you only get a count).
```
.\simplesearch.ps1 D:\Projects "quick brown" -ShowSkipped
```

Show which version you have.
```
.\simplesearch.ps1 -Version
```

To stop a long search, press **Ctrl+C**.

## What is searched

- Files that hold plain text, whatever their name: for example notes (.txt), lists (.csv), SPSS syntax
  (.sps), SAS programs (.sas) and other scripts.
- Word documents (.docx, .docm): the text, headers and footers, footnotes and endnotes, comments and
  text boxes, and the title, subject, author and keywords.
- Text removed with Track Changes in Word is still found.
- Hidden files, and every folder inside the folder you search.

How words are matched:

- Capital and small letters count as the same: `report` finds `Report`, and `å` finds `Å`.
- Letters with and without marks count as different letters: `Malmo` does not find `Malmö`, and `a`
  does not find `å`.
- The words are found exactly as you type them, including spaces.
- The whole phrase must be on one line of a text file, or in one paragraph of a Word document. A line
  break made with Shift+Enter in Word also splits it.

## What is not searched

- Old Word files (.doc). Open them in Word and save them as .docx.
- Word documents protected with a password.
- Excel, PowerPoint, PDF, pictures and zip files: their text cannot be read.
- SPSS data files (.sav, .zsav) and SAS data files (.sas7bdat).
- Charts, SmartArt and objects pasted into Word documents.
- Word's temporary files (names starting with `~$`).
- Folders that are only a link to another place. Search the real folder instead.
- Files buried in very deep folders (a full file path of about 260 letters or more).
- A few text files saved by very old programs: letters like å, ä and ö in them may not be found.

## Tips

- **Tab** finishes names for you: type `.\simp` and press Tab.
- The **up arrow** brings back your last command, so you can change it and run it again.
- **Right-click** in the PowerShell window pastes.
- To copy a folder's location: in File Explorer, hold **Shift**, right-click the folder and choose
  **Copy as path**. It comes with quotes, ready to paste.
- `cls` clears the window.

## When something goes wrong

At the end of a search you may see a line like this:

```
simplesearch: 3 items not searched (binary: 2; access denied: 1); add -ShowSkipped to list them
```

The search still worked; it just tells you what it could not read, and why:

- `binary`: not a text file (a picture, an Excel file, ...).
- `access denied`: you are not allowed to open it.
- `legacy .doc format, not supported` or `encrypted, or in legacy .doc format`: an old Word file, or one
  with a password.
- `not a valid Word document`: a damaged Word file.
- `path too long`: a file in very deep folders.
- `link, not followed`: a folder that is only a link to another place.

- **"... is not recognized ..."**: you are not in the tool's folder, or the `.\` is missing.
- **"... is not digitally signed ..."**: ask the maintainer; the file needs unblocking.
- **"... running scripts is disabled ..."**: scripts are switched off on this server. Ask the maintainer;
  the server's administrator must allow them (see "Requirements" in the README).
- **"search root not found"**: check the folder name, and use quotes if it has spaces.
