# Quick File for Outlook (classic, Windows)

A free add-in for **classic Outlook on Windows** that files email fast.
Press a key, type a few letters of a folder name, press Enter. It also guesses the right folder for you.

Everything runs on your own PC. Nothing about you or your mail is sent anywhere. The only thing it fetches from the internet is one small file from this page when Outlook starts, to see if there is a newer version. You can switch that off in Settings.

## What it does

| Key (default) | Action |
|---|---|
| **Ctrl+Shift+V** | Move the selected email(s), or the open email, to a folder |
| **Ctrl+Y** | Go to a folder |
| **Ctrl+Shift+Z** | Undo the last move |

You can change the keys in **Settings** (Quick File group on the Home tab).

- **Suggestions.** Before you type, the popup shows its best guesses for the email, then your pinned and recent folders.
- **Search.** Typing searches every folder in every account. Several words narrow it: `acme inv` finds `Clients › Acme › Invoices`.
- **Move and Undo buttons** in the popup. Enter moves and closes. Ctrl+Enter moves and opens the folder.
- **After you send an email**, it asks where to file it: in a folder, keep it in Sent Items, or send and delete the copy. For a reply it can also move the original.
- **Right-click a folder** in the popup to pin it or to never suggest it.
- **Ribbon.** The Quick File group has Move to…, Suggested, Go to…, Undo move and Settings.

## Install

You need: Windows, classic Outlook (Microsoft 365 / 2016 or later; not the "new Outlook"), and nothing else. The ready-built add-in is included.

1. On the GitHub page, click **Code › Download ZIP**.
2. Unzip it to a folder that will stay put, for example `C:\Users\<you>\OutlookQuickFile-app`. The add-in runs from this folder, so do not delete or move it afterwards.
3. **Close Outlook.**
4. Open PowerShell in that folder (in File Explorer: Shift + right-click in the folder › *Open PowerShell window here*) and run:

   ```powershell
   powershell -ExecutionPolicy Bypass -File .\install.ps1
   ```

5. Start Outlook. A **Quick File** group appears on the Home tab.

**If the Quick File group does not appear:** on some PCs Outlook ignores add-ins installed for one user only. Install it for the whole PC instead. Close Outlook, open PowerShell **as administrator** in the folder, and run:

```powershell
powershell -ExecutionPolicy Bypass -File .\install-machine.ps1
```

**If Outlook says the add-in was disabled:** go to File › Slow and Disabled COM Add-ins, and choose *Always enable this add-in*.

**If you already use another filing add-in:** turn it off (File › Options › Add-ins › Manage: COM Add-ins › Go, untick it), or both add-ins may react to the same keys.

## Update

When Outlook starts, Quick File checks this page for a newer version. If there is one, it shows a notice with a **Get it** link, and Settings shows it too. It never downloads or installs anything by itself.

To update:

1. Download the ZIP again from the GitHub page.
2. **Close Outlook.**
3. Unzip it over the same folder as before, replacing the files.
4. Run the same install script again (it unblocks the new files).
5. Start Outlook. Your settings and what it has learned are kept.

## First start

On the first start it reads your already-filed mail to learn where things go. This runs in the background in small steps. Settings shows the progress. By default it reads up to 200 emails per folder from the last 12 months; you can widen this in `settings.json` (`LearnMonths`, `LearnPerFolder`) and then click **Relearn from existing mail** in Settings.

## Remove

Close Outlook, then run the matching script:

```powershell
powershell -ExecutionPolicy Bypass -File .\uninstall.ps1
```

(or `uninstall-machine.ps1` as administrator, if you installed for the whole PC). Then delete the two folders: the one you unzipped, and the data folder below.

## Your data

Stored in `C:\Users\<you>\OutlookQuickFile`:

- `model.txt`: what it has learned (words and addresses from your mail, so treat it as private)
- `state.json`: recent, pinned and hidden folders
- `settings.json`: your settings
- `log.txt`: a log, useful when something goes wrong

## How the suggestions work

A simple statistical classifier (naive Bayes) looks at the sender, the sender's domain, the recipients, words in the subject, the start of the body (quoted replies are removed) and attachment names. It also remembers which folder each conversation lives in. It learns from every move, including drag-and-drop. Inbox and Sent Items are never suggested.

## Build from source (optional)

Only needed if you change the code. Requires Visual Studio Build Tools.

```powershell
.\build.ps1
```

Close Outlook before rebuilding, because Outlook locks the DLL while it runs. The add-in is a plain COM add-in in C# for .NET Framework 4.8 (no VSTO).

## Licence

Copyright (C) 2026 Paul Kiernan

Free software under the GNU General Public License, version 3 or later. You may use, change and share it, as long as shared versions stay under the same licence. It comes with no warranty. See [LICENSE](LICENSE).
