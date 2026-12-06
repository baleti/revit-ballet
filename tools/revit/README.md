# revit - a command line for a LIVE Revit session

Talks to the revit-ballet agent (`/v1`, see `docs/agent-protocol.md`) in a running Revit, local or in a VM, through any command that can run PowerShell
on that machine. Nothing is installed in Revit besides revit-ballet itself.

    revit status                  version, UI idle/busy/MODAL DIALOG, queue, open documents + active view
    revit docs                    open documents (* = active)
    revit run -c '<C#>'           run C# (roslyn) in the live session; -f file.py = IronPython 2.7, .py3 = CPython; globals Doc, UIDoc, UIApp
    revit watch start|stop|status record DocumentChanged in the session (survives between calls, lost when Revit exits)
    revit changes [--keep]        what changed since the last call: time, document, transaction, added/modified/deleted, id, category, name
    revit dialog [--press OK]     show / answer the modal dialog that blocks Revit
    revit cancel [job]            stop the running job (or a job id); waits until it has ended
    revit ui windows|tree|click|type|keys|focus|shot|autopilot
                                  the Windows desktop itself (UI Automation + user32 + SendKeys + GDI) inside the logged-in session:
                                  dialogs before/without the agent, screenshots; `autopilot` presses known buttons on known dialogs
    revit raw GET /v1/info        any agent request

Exit status: 0 ok, 1 script failed, 2 cannot reach Revit, 3 Revit blocked (modal dialog / busy). Use `--json` for machine output, `--port` when
several Revit sessions run.

Targets live in `~/.config/revit-ballet/bridge.json` (never in the repo):

    {"default": "vm", "targets": {
       "vm":  {"shell": ["ssh", "host", "/path/to/gssh", "powershell -NoProfile -EncodedCommand {b64}"]},
       "win": {"shell": ["powershell.exe", "-NoProfile", "-EncodedCommand", "{b64}"]}}}

`{b64}` is replaced by the base64 UTF-16 bridge script (`bridge.ps1`, which does the HTTPS call with the agent token on the target).

Verified 2026-12-05 on Revit 2026 in the offline VM: status, run, watch/changes (walls added, level renamed: dependants such as views reported too),
modal dialog detection + press.

`revit ui` needs a logged-on desktop session (ssh sessions cannot see the desktop): `bridge-ui.ps1` starts `winui.ps1` in it through a one-shot
scheduled task and collects the JSON answer; `winui.ps1` is shipped gzip-compressed inside the -EncodedCommand (stdin does not reach the guest).
Verified 2026-12-05 in Revit 2022 and 2026: window list incl. owned modal dialogs, element tree, click by name (TaskDialog buttons are `Pane`s),
full-desktop screenshot, autopilot closing a dialog unattended while a job waited behind it. Also verified: a 172 MB workshared model opened in
2022 and 2026, 246 of 246 sheets identical (id, number, name) to a cold read by rvt-ballet.

## When `revit ui` fails (it will)

`revit ui` drives an application from the operating system's side, so it is OS-level programming and fails in OS-level ways: dialogs change between
versions, custom-drawn controls have no UI Automation name, the UAC secure desktop and the lock screen are invisible, an elevated window ignores
input from a normal process. UI Automation is the convenient layer, never the only one. The layers, from convenient to crude:

- UI Automation (`windows`, `tree`, `click NAME`): finds controls by name. TaskDialog buttons appear as `Pane`s; names can be empty or localised.
- Win32 input and screenshots (`look`, `shot --grid`, `click --at X,Y`, `keys`, `type`): no framework, only pixels and key codes: `SetCursorPos` +
  `mouse_event` (or `SendInput`), `SendKeys`, `BitBlt` through `CopyFromScreen`.
- Outside the guest, in a VM only: QEMU QMP `screendump` / `send-key` (works on any desktop incl. logon/UAC; the console needs an absolute pointing device
  for clicks, not yet added to start-vm.sh).

Every failed UI-Automation step prints the evidence itself (a screenshot with a 100 px coordinate grid labelled with absolute screen pixels, window and
dialog rectangles) and points at the fallback. The autopilot never ignores a dialog silently: a dialog no rule knows, or a rule whose button cannot be
found, is logged as `UNHANDLED` with a picture on the target (`revit ui autopilot status`). Rules may carry a `keys` fallback (SendKeys syntax) used when
the button is not found; only add one you have verified.

Agent instructions (also printed by `revit --help-fallback`):

```
WHEN `revit ui` FAILS - read this (UI Automation is the convenient layer, not the reliable one; dialogs change and custom-drawn controls hide from it):
  1. revit dialog / revit status      the agent's own view of a blocking dialog (needs the agent: not before Revit has started)
  2. revit ui windows | tree RE       UI Automation: windows, controls, names. Names can be empty or localised; TaskDialog buttons are 'Pane's.
  3. revit ui look [--grid 100]       NOT optional once 1-2 fail: saves a screenshot (with a labelled coordinate grid), lists window rectangles, dialog
                                      controls with rectangles. LOOK AT THE PICTURE (you can read images), decide, then act with raw Win32 input:
  4. revit ui click --at X,Y          real mouse click at absolute screen pixels (SetCursorPos + mouse_event). Aim at the centre of the control.
     revit ui keys '{ENTER}'          SendKeys syntax: {ENTER} {ESC} {TAB} %f (Alt+F) ^s (Ctrl+S); `revit ui type 'text'` for text. Focus the window first.
  5. After EVERY action run `revit ui look` (or `revit ui shot`) again and check that the dialog really changed: a click can land on the wrong thing.
  6. In a VM, if even that fails (UAC secure desktop, lock screen, nothing logged on, screenshot black): drive the VM from outside through QEMU
     (QMP screendump / send-key; see skill revit-live). On a machine a person uses, STOP and tell the user instead of guessing.
Rules: never click Save / Synchronize / Delete / "Yes" on a real model without reading the dialog text first; a click you cannot undo needs the user.
Never run the autopilot on the user's real Revit unattended; read `revit ui autopilot status` - an UNHANDLED line means "a dialog no rule knows is open".
```
Verified 2026-12-05: unknown dialog -> autopilot logged UNHANDLED + screenshot, `look` gave the grid picture and the Close rectangle, `click --at` (pure
Win32) closed it, Revit idle again.

## Verified actions (`revit ui act`, and what the autopilot runs)

An action is not "send a click": it is *do it, then prove it worked through channels independent of how it was done*, and only then stop; if the proof is
missing, try the next actuator. Evidence channels: (1) the dialog window is gone (UI Automation), (2) **Revit's own journal**
(`%LOCALAPPDATA%\Autodesk\Revit\Autodesk Revit <year>\Journals\journal.NNNN.txt`, one new file per Revit start, written within seconds while Revit runs)
shows the expected lines after the action. The journal logs every dialog when shown (`< TaskDialog "text"`, its `Id`, buttons, default), `TaskDialogResult`
when answered, `API_SUCCESS { Added pushbutton ... }` when an add-in loaded, and even raw `Jrn.LButtonUp` mouse events. It cannot help before Revit exists, with
OS dialogs or UAC, and the "unsigned add-in" dialog writes no result line: its proof is the add-in appearing, so each action carries its own journal regexes.
Actuators in order: `uia-click`, `keys`, `rel-click` (each only if the action defines what it needs). Result: which actuator worked and how strong the proof is
(`strong: dialog gone + journal confirms` / `ok: dialog gone (no journal check defined)` / `weak` / `none`), plus what the journal says the dialog was.
Standard actions live in `ACTIONS` in `tools/revit/revit` (load-addin, ignore-unresolved, close-upgrade-notice, close-revit-error); ad hoc:
`revit ui act --dialog RE --button NAME [--journal RE] [--keys K] [--rel fx,fy]`. No actuator verified -> exit 1 with the evidence bundle (see above).
Verified 2026-12-05 on Revit 2022: happy path, forced fallback uia-click -> keys (both verified by the journal), total failure reported honestly with a gridded
screenshot, autopilot running the same actions. NOT verified: the real `load-addin` dialog (its journal id is TaskDialog_Security_Unsigned_File_Loading,
buttons 1001 Always Load / 1002 Load Once / 1003 Do Not Load, default 1003; it did not reappear once the add-in was trusted).
