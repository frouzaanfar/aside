# Aside

Meeting notes for Windows, in a small window that stays on top and is left out of screen shares.

![Aside in dark mode, with notes from a meeting](docs/dark.png)

- **Private:** people watching your shared screen don't see it. Aside checks this with a real screenshot each time you open it.
- **Fast:** type, press Enter, keep listening. Every note gets its time.
- **Yours:** plain Markdown, Word or text files in a folder you choose. No account and no network access.
- **Small:** one file of about 90 KB. Nothing to install.

## Get it

Download `Aside.exe` from the [latest release](https://github.com/frouzaanfar/aside/releases/latest) and open it. It needs Windows 10 (version 2004) or 11.
It adds itself to the Start menu and sits near the clock. If you move the file, open it once from its new place.

The program is not signed, so Windows may say it protected your PC. "More info", then "Run anyway" opens it.
Each release is built from this source by GitHub, and lists the file's SHA-256.

To update, quit Aside from its icon near the clock, then replace the file.

## Taking notes

| Key | What it does |
|---|---|
| Enter | Saves the note. The window stays where it is |
| Shift+Enter | New line in the same note |
| Ctrl+Alt+N | From any app: show Aside, come back to it, or hide it |
| Esc | Hide. Unsent text is kept |
| Ctrl+N | New meeting: type a title, then Enter |
| Ctrl+O | Previous meetings (the last 20) |
| Ctrl+M | Show or hide the notes above the box |
| Ctrl+Shift+C | Copy tidy notes: to-dos, then questions, then the rest |
| Ctrl+Shift+O | Open the notes folder |
| Ctrl+S | Save everything now (it also saves by itself) |
| Ctrl+, | Settings |
| Tab | Move between the box, the notes (which you can edit) and the buttons |
| Ctrl+Enter | Save the note with a screenshot |

Every shortcut except Shift+Enter and Tab can be changed in Settings.

Start a note with `!` for a to-do or `?` for an open question. They show in color; the file stays plain text.

The buttons at the top right do the same as the shortcuts. Point at one to see its name.

Drag the window by any empty part, and resize it by its edges. It remembers both.

If Ctrl+Alt+N is used by another program, Aside picks another shortcut. Point at the icon near the clock to see which.
Right-click the icon for Settings, or to quit.

## Settings

Open them with the gear button, Ctrl+, or the icon near the clock. Changes apply at once.

![The Appearance page in Settings](docs/settings.png)

- **General:** start with Windows, keep on top, when a pause starts a new meeting, and the privacy check.
- **Appearance:** system, light or dark; the color; the text size.
- **Files:** save new meetings as Markdown (.md), Word (.docx) or text (.txt), and choose the folder. Earlier meetings keep their format and place.
- **Shortcuts:** click one, then press the new keys. Aside refuses keys that are taken or needed for typing, and says why.

## Hidden from viewers

Each time you open `Aside.exe`, it takes a screenshot and checks that the window is not in it. The bottom left corner shows the result.
A red frame and "VIEWERS CAN SEE THIS" mean you should not use it while sharing. Check it once in your own meeting app too. Right-click the icon near the clock to check again.

## Where things are

- Notes: `Documents\Aside` unless you chose another folder, one file per meeting, named by date, time and title.
- After 90 minutes without a note (you can change this), the next note starts a new file. A meeting you opened from the list stays open until you hide the window.
- Settings and unsent text: `%APPDATA%\Aside`.
- If another program changes a file while you edit it, the other version is kept beside it as `(other version ...)`.
- Word files: close the file in Word before you take notes in it, because Word locks it. Until then Aside keeps your text and keeps trying.
  Aside writes only its own notes, so if you edited the file in Word, a copy with your formatting is kept beside it first.

## OneNote, Word, Outlook, Teams

Use "Copy tidy notes" and paste. Headings and bullets come across as formatting. Pictures come across as their file name only.

## Building it

`Aside.cs` is all of the source, and the C# compiler that comes with Windows builds it. In PowerShell, in this folder:

```powershell
& "$env:WINDIR\Microsoft.NET\Framework64\v4.0.30319\csc.exe" /target:winexe /optimize /win32icon:Aside.ico /r:System.IO.Compression.dll /out:Aside.exe Aside.cs
```

`Tests.cs` drives the real window, key by key. Its command is at the top of the file.

To release a version, change `AssemblyVersion` in `Aside.cs`, add it to `CHANGELOG.md`, and push a tag such as `v2.3`. GitHub builds it, tests it and publishes it.

## License

[MIT](LICENSE)
