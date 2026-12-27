# MergeTool

Windows mail-merge tool in one AutoHotkey v2 script, `MergeTool.ahk`. It drives Word, Excel and Outlook over COM to
turn a Word template and an Excel data source into personalised emails, separate files (PDF or Word), or printed
output.

## Build

- Run `MergeTool.ahk` with AutoHotkey v2 to test it. `.\publish.ps1` builds `artifacts\publish\MergeTool.exe` and
  `artifacts\installer\MergeTool-Setup-<version>.exe` (Inno Setup 6, `installer\MergeTool.iss`), then writes
  `artifacts\SHA256SUMS.txt`. `-SkipInstaller` builds only the exe.
- The version is set once, in `AppVersion := "x.y.z"` at the top of the script. The `;@Ahk2Exe-Let` line directly
  under it stamps the exe, and `publish.ps1` fails if the two disagree. Keep them next to each other.
- Commits for a release are titled `MergeTool x.y.z: <what changed>`.

## Releases and updates

The updater reads `releases/latest`, so every release needs: tag `v<version>` matching `AppVersion`, published
(not a draft or pre-release), with `MergeTool.exe`, `MergeTool-Setup-<version>.exe` and `SHA256SUMS.txt` listing
both. An update whose file isn't in the sums is refused. Never change the installer's `AppId`: upgrades and the
app use it to find the install.

The `Updates` section at the end of the script is ported from SnagDL and is identical in MergeTool, SheetSplit and
CSVSweep. Only `UpdBusyWith`, `UpdLock` and `UpdStatus` are written per app. Port changes to it across all four
repos.

## Safety

- **Email Merge really sends.** `MergeToEmailDirect` hands each message to Outlook's Outbox. Test with a data
  source whose addresses are your own. `MergeToEmail`/`CreateOutlookDraft` (drafts only) exist but are not wired
  to the GUI.
- `ConfirmEmailMerge` must run before `MergeToEmailDirect`: it stops on missing attachments and asks before sending.
  A chosen account that is missing stops the merge; it must never fall back to the default account.
- Don't poll Outlook during or after a send. Checking the Outbox every few seconds seemed to hold emails there, so
  the end-of-run check looks at most twice, 30 seconds apart. Only read the item count: opening a waiting email can stop it.
- The delay between sends (default 15 seconds) keeps mail servers from flagging the run as spam. Keep it.
- The template is always opened read-only, so a merge can't change it.
- Every merge closes its documents and quits Word, Excel and Outlook automation in a `finally` block. A new code
  path that opens one must do the same, or `WINWORD.EXE` is left running hidden.
- `UpdBusyWith` must report every job that holds Word, Excel or Outlook open, so an update never closes the app
  in the middle of one.

## Decisions to keep

- `MergeTool.exe` embeds the AutoHotkey interpreter (GPLv2). `THIRD-PARTY-NOTICES.txt` (the notice plus the
  GPLv2 text) is in the repo root and the installer copies it beside `LICENSE.txt`. Keep both; the app's own
  code stays MIT. Attach the file to every release too: it is the portable exe's only copy, and the
  About box points to it.
- Data comes from the workbook's **first worksheet**, whatever it's named, with row 1 as headers. Opening it tries
  four ways in order: Word's own detection, ACE.OLEDB.16.0, ACE.OLEDB.12.0, then Jet 4.0 for `.xls`. The error
  lists each attempt.
- Per-record failures are counted, not fatal. The summary shows the first 10 errors. Cancel stops at the next
  record; a print job is one operation and can only be cancelled before it is sent.
- PDF export is limited to the template's page count, or Word adds blank trailing pages.
- The email body is the merged template saved as filtered HTML, with local images attached inline (`cid:`), because
  Gmail and Outlook do not show base64 data URIs.
- Print merges every record into one document, then calls `PrintOut`: copies and collation belong to the print
  job, not the merge.
- Settings live in `MergeTool_config.ini` beside the script/exe (git-ignored). Keep the key names stable, or users
  lose their saved choices. Paths are restored only if the file still exists.

## Style

Comments and messages are plain and explain why. Line endings are CRLF for `.ahk`. Keep the README's tables in
step with behaviour.
