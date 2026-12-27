# MergeTool

A Windows mail-merge application written in AutoHotkey v2. It drives Microsoft Word, Excel, and Outlook through COM automation to turn one Word template plus one Excel data source into personalised emails, individual files, or printed output.

Everything runs from a single script, `MergeTool.ahk`. The [latest release](https://github.com/DaanishSuhood/MergeTool/releases/latest) has an installer, `MergeTool-Setup-<version>.exe`, and a portable `MergeTool.exe`; neither needs an AutoHotkey install, and both update themselves from this repo's releases.

---

## Requirements

| Requirement | Notes |
|---|---|
| Windows | Tested on Windows 10/11 |
| [AutoHotkey v2.0+](https://www.autohotkey.com/) | Only needed to run the `.ahk` script; `MergeTool.exe` runs without it. The script declares `#Requires AutoHotkey v2.0` and will not run under v1 |
| Microsoft Word | Required for every merge type (template opening, merge execution, PDF export) |
| Microsoft Excel | Required only for the **Generate Contact Sheet** button |
| Microsoft Outlook (desktop) | Required for Email Merge; must be configured with at least one account |
| Microsoft Access Database Engine (ACE OLEDB) | Usually installed with Office. Used to read the Excel data source |

## Getting started

- **Installer:** run `MergeTool-Setup-<version>.exe` from the [latest release](https://github.com/DaanishSuhood/MergeTool/releases/latest); see [Installing](#installing).
- **Portable:** put `MergeTool.exe` from the same release in its own folder and double-click it. No AutoHotkey install needed.
- **Script:** install AutoHotkey v2, then double-click `MergeTool.ahk` (or run `AutoHotkey.exe MergeTool.ahk`).

The MergeTool window opens; settings from the previous session are restored automatically.

---

## Installing

1. Download `MergeTool-Setup-<version>.exe` from the
   [latest release](https://github.com/DaanishSuhood/MergeTool/releases/latest).
2. Run it. It installs for your user account only, to `%LOCALAPPDATA%\Programs\MergeTool`, so there is no
   UAC prompt.
3. Keep or untick **Create a Start menu shortcut** and **Create a desktop shortcut**; both are ticked by
   default. On the last page, tick **Launch MergeTool** to start it right away.

**No install needed?** The release also has a portable `MergeTool.exe`. Put it in a folder of its own, since it saves `MergeTool_config.ini` beside itself.
Or run `MergeTool.ahk` directly with AutoHotkey v2.

To upgrade, let MergeTool do it (see [Updating MergeTool](#updating-mergetool)), or run a newer setup over the
existing install; there's no need to uninstall first, and your saved preferences are kept.

**Uninstalling:** go to **Settings → Apps → Installed apps → MergeTool → Uninstall**. This removes the
program and both shortcuts, along with your saved preferences in `MergeTool_config.ini`. Your templates, data and merged files are never touched.

> **"Windows protected your PC" warning:** MergeTool isn't code-signed, so SmartScreen may warn about
> it. Click **More info → Run anyway** to continue. To check that your download is the genuine file,
> compare it with the release's `SHA256SUMS.txt`: in PowerShell, run
> `Get-FileHash .\MergeTool-Setup-<version>.exe` and check that the hash matches.

---

## Updating MergeTool

Every time MergeTool starts, it asks the GitHub API for the
[latest release](https://github.com/DaanishSuhood/MergeTool/releases/latest) (drafts and pre-releases
are skipped). If that release is newer, it asks whether to update, and **Help → Check for updates**
becomes **Help → Install MergeTool <version>**. It never asks in the middle of a merge, Load Fields or contact sheet; use the Help
menu once it is done. **Help → Check for updates** runs the check by hand, and **Help → About** shows
the version you have.

Saying yes:

1. MergeTool downloads the release file that matches how it was installed, plus `SHA256SUMS.txt`, and
   checks the file's hash. A missing or mismatched checksum stops the update, and nothing is changed.
2. Only then does MergeTool close and hand over to a helper, which:
   - **Installed copy**: runs `MergeTool-Setup-<version>.exe /SILENT`. It upgrades in place, keeping the
     folder and the shortcut choices.
   - **Portable copy**: moves the old `MergeTool.exe` aside, copies the new one in, and deletes the old
     one. If the copy fails, the old exe is put back.
3. The helper starts the new MergeTool. If anything failed, it starts the old copy again and shows the
   error.

A copy counts as installed when the installer's uninstall entry points at the folder it is running
from; anything else is treated as portable. Running `MergeTool.ahk` as a script only offers to open the
release page, since a script has no exe to swap (`git pull` updates a checkout). The helpers and the
log of the last update are written to `%TEMP%` as `MergeTool-update-check.*` and `MergeTool-self-update.*`.

1.0.0 has no updater, so a 1.0.0 copy has to be replaced by hand once.

---

## How it works

### 1. Choose your files

- **Template** — a Word `.docx` or `.doc` containing merge fields (`«Name»`, `«Email»`, …) inserted via Word's *Mailings → Insert Merge Field*.
- **Data Source** — an Excel `.xlsx`, `.xlsm`, `.xlsb`, or `.xls` workbook. Data is read from the workbook's **first worksheet**, whatever it's named, with the first row treated as column headers.

If you don't have a contact list yet, **Generate Contact Sheet…** creates a new workbook pre-populated with the columns `Name`, `Email`, `Subject`, `CC`, `BCC`, `Attachment`, opens it in Excel, and selects it as the data source.

### 2. Load fields

Click **Load Fields**. The tool opens the template read-only, connects it to the workbook, and reads the column names into every field dropdown. The status bar reports how many fields and records were found.

For email merges, columns named `Email`, `Subject`, `CC`, `BCC` and `Attachment` are picked for you. Check them, and choose any that were left empty.

Field loading must succeed before a merge can start.

### 3. Pick a merge type

Selecting a merge type swaps the options panel and resizes the window to fit; the choice is remembered between sessions.

---

## Merge types

### Email Merge

Renders the template for each record as HTML and sends it through Outlook. Emails go to the Outlook **Outbox** via `MailItem.Send()`.

| Option | Purpose |
|---|---|
| **Send From** | Which configured Outlook account to send as. **Refresh** re-reads the account list from Outlook. |
| **Delay** | Seconds to wait between sends (0–600, default 15). Helps avoid mail-server rate limits and spam blocks. |
| **Email Field** | Column holding the recipient address. Required. |
| **Subject** | Column holding the subject line. Required. |
| **CC Fields / BCC Fields** | Up to three columns each; non-empty values are joined with `;`. |
| **Attach Fields** | Up to three columns holding per-recipient file paths. If any file is missing, nothing is sent and MergeTool lists what it couldn't find. |
| **Common Attach** | One file attached to every message. |

The email body is the template merged for that record, exported by Word as *Filtered HTML*. Pictures in the template are attached inline (`cid:`), so they show in Gmail and Outlook.

Word shrinks large pictures into blurry JPGs. For a sharp result, resize a picture to the size it should appear (at 96 dpi) and save it as PNG before you insert it.

**Before anything is sent**, MergeTool checks every record, then shows the sender, the subject, how many emails will go out and how many have attachments, and asks you to confirm.

**Send log:** each merge writes `<data source> - send log <date time>.csv` beside the data source (or in Documents if it can't write there), with the time, address, subject and result of every email. If a run stops partway, use it to see who was already handed to Outlook, and run the rest from a workbook with only the remaining people.

### Document Merge

Creates one PDF file per record.

| Option | Purpose |
|---|---|
| **Filename Field** | Column used to name each file |
| **Prefix** | Optional string prepended to every filename |
| **Output Folder** | Destination; created if it doesn't exist |

Filenames are sanitised (invalid Windows characters replaced with `_`, trimmed to 200 characters, empty values become `Document`), and collisions are resolved by appending `_1`, `_2`, … PDF export is limited to the template's page count to avoid blank trailing pages.

When the merge finishes you're offered a shortcut to open the output folder.

### Printer Merge

| Option | Purpose |
|---|---|
| **Printer** | Chosen from the installed printers; the selection is remembered |
| **Copies** | 1–99 copies of each record |
| **Collate copies** | On: each copy prints as a complete set. Off: copies of each page print together |

All records merge into a single document, which is then sent to the printer with `PrintOut` so copy count and collation apply to the job as a whole. A confirmation dialog showing printer, record count, and total documents appears before anything prints.

---

## Progress, cancelling, and errors

- The progress bar, status line, and detail line update per record.
- **Cancel** stops document and email merges at the next record boundary. (A print job is a single operation and can only be cancelled before it's sent.)
- Per-record failures are counted rather than aborting the run. A summary dialog at the end lists successes, failures, and up to the first 10 error messages.

## Saved preferences

Settings are written to `MergeTool_config.ini` next to the script or exe, under a `[Settings]` section:

| Key | Saved value |
|---|---|
| `LastTemplate` | Last selected Word template |
| `LastDataSource` | Last selected Excel workbook |
| `LastOutputFolder` | Last document-merge output folder |
| `LastMergeType` | `email`, `documents`, or `print` |
| `LastPrinter` | Last selected printer |
| `LastSendFromAccount` | Last selected Outlook account |
| `LastEmailDelaySeconds` | Delay between email sends |

Paths are only restored if the file still exists. Delete the INI file to reset everything.

---

## Troubleshooting

**"Failed to open data source"**
The tool tries four connection methods in order: Word's own auto-detection, `Microsoft.ACE.OLEDB.16.0`, `Microsoft.ACE.OLEDB.12.0`, and (for `.xls`) `Microsoft.Jet.OLEDB.4.0`. The error lists what each attempt reported. Common causes:
- The workbook is open in Excel — close it and retry.
- Your data is on a later sheet — only the first worksheet is read. Move it to the front of the workbook.
- No ACE OLEDB provider installed; install the Microsoft Access Database Engine matching your Office bitness.

**No fields listed after Load Fields**
The first row of the first worksheet must contain header names, and the sheet must contain at least one data row.

**Outlook account dropdown only shows "(Default Account)"**
Outlook isn't running or isn't configured. Start Outlook, then click **Refresh**. If the account you chose is missing when the merge starts, MergeTool stops instead of sending from another one.

**Emails sit in the Outbox**
That's by design — messages are handed to Outlook, which sends them on its own schedule. Press Send/Receive in Outlook to flush the Outbox immediately. If the merge summary says emails are still waiting and the number doesn't go down, close Outlook and open it again. Don't run the merge again, or people will get the email twice.

**Merge fields print literally instead of being replaced**
The template's fields must be real Word merge fields, not typed text. Insert them from Word's *Mailings* ribbon.

**Word or Excel processes left running**
Every merge closes documents and quits its application in a `finally` block, but a hard kill of the script can orphan a process. End `WINWORD.EXE` / `EXCEL.EXE` in Task Manager if that happens.

---

## Building a release

Needs [AutoHotkey v2](https://www.autohotkey.com/) (for Ahk2Exe) and
[Inno Setup 6](https://jrsoftware.org/isinfo.php) (`winget install --id JRSoftware.InnoSetup -e`). Then:

```powershell
.\publish.ps1                 # artifacts\publish\MergeTool.exe + artifacts\installer\MergeTool-Setup-<version>.exe
.\publish.ps1 -SkipInstaller  # only the .exe
```

Either way it also writes `artifacts\SHA256SUMS.txt` to attach to the release. The installer is built
from [`installer\MergeTool.iss`](installer/MergeTool.iss). The version comes from the `AppVersion := "x.y.z"`
line at the top of `MergeTool.ahk`, so bump it there before a release. Ahk2Exe stamps the exe from that
same line, and `publish.ps1` checks that the two agree. The icon is set by the `;@Ahk2Exe-…` lines,
so keep `MergeTool.ico` beside the script.

**The updater depends on the release layout**, so every release needs:

| What | Why |
| --- | --- |
| Tag `v<version>`, matching `AppVersion` | Compared with the running version |
| A published, non-pre-release release | `releases/latest` ignores drafts and pre-releases |
| `MergeTool.exe` | What portable copies download |
| `MergeTool-Setup-<version>.exe` | What installed copies download |
| `SHA256SUMS.txt` listing both | An update whose file is not listed, or does not match, is refused |

```powershell
gh release create v1.1.0 artifacts\publish\MergeTool.exe artifacts\installer\MergeTool-Setup-1.1.0.exe artifacts\SHA256SUMS.txt THIRD-PARTY-NOTICES.txt
```

---

## Notes on the code

`MergeTool.ahk` is organised in labelled sections: COM constants, GUI construction (one creation function per options panel plus show/hide/layout helpers), data-source access (`OpenDataSource`, `EnumerateFields`, `GetRecordCount`, `GetFieldValue`, `SetActiveRecord`), a Word session wrapper (`InitializeWordSession` / `CleanupWordSession`), one merge routine per type (`MergeToDocuments`, `MergeToEmailDirect`, `MergeToPrinter`), preference persistence, and the updater (`Updates`, the same in every AHK app with one; MergeTool's own hooks into it are `UpdBusyWith`, `UpdLock` and `UpdStatus`).

`MergeToEmail` and `CreateOutlookDraft` implement a draft-creating variant of the email merge (messages saved to Drafts rather than sent). They are complete but not wired to the GUI, which calls `MergeToEmailDirect` instead.

---

## License

[MIT](LICENSE)

The released exe contains the AutoHotkey v2 interpreter, which is under the GNU GPL v2. See [THIRD-PARTY-NOTICES.txt](THIRD-PARTY-NOTICES.txt).
