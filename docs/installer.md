# Revit Ballet Installer

## Overview

The installer is a self-contained Windows Forms executable (`installer.exe`) that deploys the Revit Ballet plugin to all detected Revit versions on the machine. It is built on Linux and deployed to Windows via SCP.

## Build & Deploy Pipeline

```bash
# 1. Build commands for target Revit version(s)
cd ~/revit-ballet/commands
dotnet build -c Release -p:RevitYear=2024    # single version
# or all versions:
for i in {2026..2020}; do dotnet build -c Release -p:RevitYear=$i; done

# 2. Build installer (embeds built DLLs as resources, deduplicates shared files)
cd ~/revit-ballet/installer
dotnet build -c Release

# 3. SCP to Windows and run
scp -i ~/.ssh/dev-vm-key installer/bin/Release/installer.exe daniel@192.168.231.1:'C:\Users\Daniel\Desktop\installer.exe'
ssh daniel@192.168.231.1 -i ~/.ssh/dev-vm-key 'powershell -NoProfile -Command "Start-Process C:\Users\Daniel\Desktop\installer.exe -ArgumentList \"--quiet\",\"--hot-reload\" -Wait -NoNewWindow"'
```

> The installer is a Windows-subsystem program (no console window flashes on double-click), so PowerShell does not wait for it: use `Start-Process ... -Wait -PassThru` (the exit code is `.ExitCode`), or redirect its output. In quiet mode it prints to the console it was started from.

> **Always pass `--hot-reload`** so new commands are immediately available via `InvokeAddinCommand` without restarting Revit.

## Command-Line Flags

| Flag | Description |
|------|-------------|
| `--quiet` / `-q` | Run headlessly (no UI dialogs); print results to stdout. Required for SSH use. |
| `--verbosity 0\|1\|2` | Controls output detail in quiet mode (default: 1). |
| `--hot-reload` | Also copy DLLs to `%appdata%\revit-ballet\hot-reload\{year}\` for immediate pickup by `InvokeAddinCommand`. |
| `--engines all\|none\|name[,name...]` | Which script engines to install under `engines/<name>/` (`roslyn`, `ironpython2`, `cpython3`). Default `all`. Engines installed earlier but not listed are removed. |
| `--remote-picker ask\|on\|off\|keep` | The optional *remote command picker* (a tray program with the global hotkey Win+`, see below). Interactive default `ask` (a dialog, unchecked unless already installed); quiet default `keep` (leave it as it is, refresh an installed one). |
| `/uninstall` | Run uninstaller instead of installer. |

### Verbosity levels

- **0** — one-line summary: `updated: 2025; pending restart: 2024`
- **1** — grouped list with restart notice (default)
- **2** — full trace: detected installs, exact paths, per-file operations, registry steps

## What the Installer Does

1. **Detects Revit installations** — scans `%appdata%\Autodesk\Revit\Addins\{year}\` for years 2020–2026
2. **Extracts embedded resources** — DLLs are embedded per-year with deduplication (shared files stored once)
3. **Deploys to Addins folder** — copies `revit-ballet.dll` and dependencies to `Addins\{year}\revit-ballet\`
4. **Handles locked files** — if Revit is running, writes to a `revit-ballet.update\` folder instead; Startup.cs applies it on next Revit launch
5. **Deploys script engines** — `engines/<name>/` next to `revit-ballet.dll` (see `docs/agent-protocol.md`); `--engines` selects which
6. **Deploys keyboard shortcuts** — merges custom shortcuts into `KeyboardShortcuts.xml` per Revit version
6. **Registers uninstaller** — adds entry to Windows Add/Remove Programs
7. **Registers trusted addins** — adds to Revit's addin trust list
8. **Hot-reload dir** *(with `--hot-reload`)* — copies DLLs to `%appdata%\revit-ballet\hot-reload\{year}\`

## Remote command picker (optional component)

`remote/RevitBalletRemote` is built by `Build.sh` and embedded in the installer as three resources (`remote/RevitBalletRemote.exe`, `remote/RevitBallet.Core.dll`,
`remote/Newtonsoft.Json.dll`). It is **opt-in**: nothing is installed unless the dialog box is ticked or `--remote-picker on` is given.

- installs to `%LOCALAPPDATA%\revit-ballet\remote-picker\` (per user, no admin) and starts with Windows through `HKCU\...\Run\RevitBalletRemote`;
  the interactive installer also starts it at once, the quiet one leaves that to the next sign-in;
- `--remote-picker off`, or unticking the box on a later run, stops it and removes the files and the Run value; uninstalling Revit Ballet does the same;
- its settings are `%APPDATA%\revit-ballet\remote.json` (hotkey, other machines); the installer never touches it;
- details and tests: `docs/remote-commands-and-query-dsl.md`, `tests/vm/remote-picker.sh`.

## Hot-Reload Mechanism

The same folder also feeds the agent server: after `--hot-reload`, `POST /v1/admin/reload` on a running Revit swaps the agent runtime to the new
build (jobs, `/v1` routes, dialog handling) without a restart. Details: `docs/agent-protocol.md`, "Hot reload".


When Revit is running, the Addins folder DLL is locked by Revit's process. Two mechanisms allow picking up new code without restarting Revit:

### `.update` folder (automatic)
When the Addins DLL is locked, the installer writes to `Addins\{year}\revit-ballet.update\` instead. `Startup.cs` detects this folder on next Revit launch and swaps it in before any commands run.

### Hot-reload dir (immediate, via `--hot-reload`)
The installer also writes to `%appdata%\revit-ballet\hot-reload\{year}\`. `InvokeAddinCommand` checks this directory **first** on every invocation, loading the DLL via `Assembly.Load(bytes)` (no file lock). This means a build-deploy cycle makes new commands available immediately — no Revit restart needed.

```
%appdata%\revit-ballet\
  hot-reload\
    2024\
      revit-ballet.dll    ← InvokeAddinCommand reads this first
      *.dll               ← dependencies
    2025\
      ...
```

## Redeploying to a machine where Revit is open

Revit does not need to be closed for changes that touch only Revit Ballet. Per component:

| What changed | Do this | Takes effect |
|---|---|---|
| Commands, grid, any `revit-ballet.dll` code | `Build.sh`, run `installer.exe --quiet --hot-reload --shortcuts none --remote-picker keep` on the machine, then `POST /v1/admin/reload` (below) | the next command invocation; windows already open keep the old code, close and reopen them |
| Agent runtime (`/v1`, jobs, engines loader) | same, the reload call swaps it | immediately |
| Remote command picker | the installer refreshes the files and **stops the running picker**; quiet mode does not start it again, so run `%LOCALAPPDATA%\revit-ballet\remote-picker\RevitBalletRemote.exe` | when started |
| Installed copy / next Revit start | the same installer run also stages `Addins\<year>\revit-ballet.update`, applied on the next Revit launch | next launch |

* `--hot-reload` is what makes this work: the DLLs are also written to `%APPDATA%\revit-ballet\hot-reload\<year>\`, which is never locked. The installer's closing line "restart Revit to load updates" is generic and can be ignored with `--hot-reload`.
* Pass `--shortcuts none` on machines that have moved to the picker: the quiet default (`auto`) puts the Revit Ballet entries back into `KeyboardShortcuts.xml`.
* Reload call: `curl.exe -sk -X POST -H "X-Auth-Token: <token>" https://127.0.0.1:<port>/v1/admin/reload`, token from `%APPDATA%\revit-ballet\runtime\network\token`, port the first open one in 23717-23817 (one per Revit process, repeat per Revit). `200` answers `{"reloaded":true,"build","loadedFrom":"hot-reload","previousBuild"}`; check `loadedFrom` and that `build` changed. Windows PowerShell 5 `Invoke-WebRequest` fails the TLS handshake with the self-signed certificate; `curl.exe` works.
* Build from the branch that has the work (the installer version and its `Removed N retired shortcuts` line show which one you have). A release `installer.exe` is the same file as a local `installer/bin/Release/installer.exe` of that commit.

## Output Examples

```
# --verbosity 0
updated: 2025; pending restart: 2024

# --quiet (default verbosity 1)
Successfully updated:
  - Revit 2025
Updated (restart Revit to use new version):
  - Revit 2024
Restart Revit to load updates or use commands immediately via InvokeAddinCommand.

# --quiet --verbosity 2
Already installed: True
Loading file mapping...
Detecting Revit installations...
  Found: Revit 2024 -> C:\Users\Daniel\AppData\Roaming\Autodesk\Revit\Addins\2024
  Found: Revit 2025 -> C:\Users\Daniel\AppData\Roaming\Autodesk\Revit\Addins\2025
Target dir: C:\Users\Daniel\AppData\Roaming\revit-ballet
Extracting files...
  [Revit 2024] Updating -> ...\Addins\2024\revit-ballet
  [Revit 2024] Files locked, using update folder...
    update folder: ...\Addins\2024\revit-ballet.update
  [Revit 2024] Hot-reload dir updated -> ...\revit-ballet\hot-reload\2024
  [Revit 2025] Updating -> ...\Addins\2025\revit-ballet
    revit-ballet.dll
    revit-ballet.addin -> ...\Addins\2025\revit-ballet.addin
  [Revit 2025] Hot-reload dir updated -> ...\revit-ballet\hot-reload\2025
...
```

## File Layout (installed)

```
%appdata%\Autodesk\Revit\Addins\{year}\
  revit-ballet.addin              ← Revit plugin manifest
  revit-ballet\
    revit-ballet.dll              ← main plugin DLL
    *.dll                         ← dependencies (Roslyn, SQLite, etc.)
  revit-ballet.update\            ← staging area when files locked (cleaned on next launch)

%appdata%\revit-ballet\
  hot-reload\{year}\              ← hot-reload copies (--hot-reload only)
  uninstaller.exe
  network\token
  documents
  ...
```

## Implementation Notes

- Built as a .NET Framework 4.8 WinForms app (runs on Windows without .NET 8)
- DLLs are embedded as manifest resources during `dotnet build` via a Python pre-build script that deduplicates shared files
- The installer can also function as an uninstaller when renamed to contain "uninstall" or called with `/uninstall`
- Source: `installer/Installer.cs`
