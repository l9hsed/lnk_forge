---

# lnk_forge

> A tiny Windows utility that forges `.lnk` shortcut files with a custom command, a camouflage icon, and an optional disguised extension. Built for red-team labs, CTF prep, and anyone who wants to understand how Windows shortcuts really work.

![platform](https://img.shields.io/badge/platform-Windows%2010%20%7C%2011-0078D6?style=flat-square)
![python](https://img.shields.io/badge/python-3.9%2B-3776AB?style=flat-square)
![license](https://img.shields.io/badge/license-MIT-green?style=flat-square)

---

## What it does

`lnk_forge` builds a real Windows `.lnk` file and lets you control every field that matters:

- **The command** — any executable plus arguments (`calc.exe`, `powershell -W Hidden ...`, your own binary).
- **The visible name** — `belge.txt` looks like a text file, but the underlying shortcut still runs.
- **The icon** — borrow the Notepad, text-document, or generic-file icon so it blends in.
- **The window style** — normal, maximized, or minimized.
- **Admin elevation** — flip the `RunAsUser` flag so the shortcut triggers a UAC prompt on double-click.

No magic, no obfuscation layer, no dropper. Just a clean, well-commented builder around `WScript.Shell` and a couple of bytes patched into the LNK header.

---

## Why

Windows shortcuts are one of the oldest tricks in the book, and they keep showing up in phishing simulations, red-team engagements, and malware analysis write-ups. `lnk_forge` exists so you can **build one in ten seconds, inspect it, and understand exactly what's inside** — instead of downloading someone else's mystery file.

Use it in a lab. Use it in a CTF. Use it to teach a junior analyst why "it's just a text file" is a sentence that should make them pause.

---

## Requirements

- Windows 10 or 11
- Python 3.9+
- [`pywin32`](https://pypi.org/project/pywin32/)

```
pip install pywin32
```

---

## Quick start

The simplest possible shortcut:

```
python lnk_forge.py --cmd "calc.exe"
```

You get `%USERPROFILE%\Desktop\belge.txt.lnk`. Double-click it and the calculator opens.

A more interesting one — a hidden PowerShell that writes to `%TEMP%`:

```
python lnk_forge.py --cmd "powershell -NoP -W Hidden -c \"whoami > %TEMP%\\out.txt\"" --name fatura --ext pdf --hidden
```

An elevated Notepad with a text-file icon:

```
python lnk_forge.py --cmd "notepad.exe" --admin --icon "imageres.dll,102"
```

---

## Taming the quoting nightmare

Nested quotes in `cmd.exe` are a rite of passage and a waste of an afternoon. If your command contains quotes, `%TEMP%`, or backslashes, **write it to a file and use `--cmd-file`** instead:

```
echo powershell -NoP -W Hidden -c "whoami > %TEMP%\out.txt" > cmd.txt
python lnk_forge.py --cmd-file cmd.txt --name fatura --ext pdf --hidden
del cmd.txt
```

What's in the file is exactly what gets passed to the shortcut. No shell mangling, no surprises.

---

## Options

| Flag | Default | Description |
|---|---|---|
| `--cmd` | — | Command to run (mutually exclusive with `--cmd-file`) |
| `--cmd-file` | — | Read the command from a file instead |
| `--name` | `belge` | Base filename (without extension) |
| `--ext` | `txt` | Visible extension. Pass empty string to keep the real `.lnk` visible. |
| `--icon` | `shell32.dll,70` | Icon location (`dll,index` form) |
| `--out` | Desktop | Output directory |
| `--hidden` | off | Set `WindowStyle=7` (minimized). Real hiding is the target's job. |
| `--window-style` | `1` | `1` normal, `3` maximized, `7` minimized |
| `--desc` | `Text Document` | Shortcut description shown in tooltips |
| `--admin` | off | Set `RunAsUser` — double-click triggers UAC |

---

## How it works (the short version)

1. `WScript.Shell.CreateShortCut()` writes a standard LNK with `TargetPath`, `Arguments`, `WorkingDirectory`, `IconLocation`, and `WindowStyle`.
2. If `--admin` is set, the script patches one bit in the LNK header: `RunAsUser` at offset `0x14`. Nothing else is touched — especially not `IsUnicode`, which WScript.Shell already handles correctly.
3. The result is verified against the LNK magic (`0x4C`) and CLSID before the script exits.

The `.lnk` extension stays on disk. Windows Explorer hides it for registered types, so `belge.txt.lnk` shows up as `belge.txt`. That's not a bug — that's how Windows has worked for thirty years.

---

## What it is *not*

- Not a dropper. It doesn't download anything.
- Not a persistence tool. It creates one file and exits.
- Not an evasion framework. The LNK is a plain, inspectable shortcut.
- Not a replacement for understanding the format. Read the code — it's short on purpose.

---

## Safety

Shortcuts are a **dual-use** artifact. `lnk_forge` is meant for labs, CTFs, phishing simulations you have permission to run, and malware-analysis practice. Dropping a forged LNK on someone else's machine is a crime in most jurisdictions and a bad look in all of them.

If you're building a phishing simulation, get it in writing first. If you're analyzing a sample, keep it in a VM. If you're learning, stay curious and stay legal.

---

## License

MIT. Do what you want, keep the notice, don't blame me.

---

## Contributing

Issues and PRs welcome. If you find a Windows version where the `RunAsUser` patch misbehaves, open an issue with the LNK header dump and the Windows build number — that's the kind of bug report that gets fixed in an afternoon.

---

*Built for the curious. Shipped with the lamp on.*

---