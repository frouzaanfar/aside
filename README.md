# Minutemoth

You're sharing your screen, someone says a thing worth keeping, and your notes are the last window you want everyone to see. Minutemoth is a small window for that moment. It stays on top for you, and Windows leaves it out of what the others get.

![Notes being typed in Minutemoth over a slide, beside what viewers see, which is only the slide](docs/demo.gif)

Type, press Enter, keep listening. Each note gets its time and goes into a Markdown, Word or text file in a folder you choose. Minutemoth has no account and never goes online.

## Get it

Download `Minutemoth.exe` from the [latest release](https://github.com/frouzaanfar/minutemoth/releases/latest) and open it. It's one small file, for Windows 10 (version 2004) or 11.

It isn't signed, so Windows may warn you the first time ("More info", then "Run anyway"). GitHub builds each release from this source and lists its SHA-256, if you'd like to check.

To update, quit Minutemoth from its icon near the clock and replace the file.

## Before you trust it in a call

When you open `Minutemoth.exe`, it takes a real screenshot and looks for itself in it. If you see a red frame and "VIEWERS CAN SEE THIS", don't use it while sharing. I've shared my screen in Google Meet, Zoom, Microsoft Teams and Jitsi Meet, and Minutemoth stayed hidden in all four. If you use something else, try it there once first (I can't test them all).

## The keys worth knowing

| Key | What it does |
|---|---|
| Enter | Save the note |
| Shift+Enter | New line |
| Ctrl+Alt+N | Show or hide Minutemoth, from any program |
| Ctrl+N | New meeting |
| Ctrl+O | Previous meetings |
| Ctrl+Shift+C | Copy tidy notes, to-dos first |
| Ctrl+Enter | Save the note with a screenshot |
| Ctrl+, | Settings |

Start a note with `!` for a to-do or `?` for an open question. Settings has the remaining shortcuts, and you can change nearly all of them there, along with the colors, file format and folder.

![The Appearance page in Settings](docs/settings.png)

## Your files

- Notes live in `Documents\Minutemoth` unless you move them, one file per meeting.
- After 90 minutes without a note, the next one starts a new meeting (you can change that).
- Unsent text is saved about once a second in `%APPDATA%\Minutemoth`, so a crash shouldn't cost you the thought.
- Word locks open files. Close the meeting in Word before adding notes to it.
- Tidy notes paste into Word with their headings and bullets. Pictures paste as file names.

## Build it yourself

All the source is in `Minutemoth.cs`, and Windows already has the compiler. In PowerShell, in this folder:

```powershell
& "$env:WINDIR\Microsoft.NET\Framework64\v4.0.30319\csc.exe" /target:winexe /optimize /win32icon:Minutemoth.ico /r:System.IO.Compression.dll /out:Minutemoth.exe Minutemoth.cs
```

The command for the tests is at the top of `Tests.cs`.

## License

[MIT](LICENSE)
