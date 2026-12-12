# The lean shell add-in (no Revit restart for command changes)

Revit loads an add-in DLL once and keeps it for the whole session. Anything Revit instantiates from that DLL (a keyboard shortcut,
a ribbon button, the command picker) therefore runs the code of the DLL that was current at Revit's start. To make code changes
take effect without restarting Revit, the DLL that Revit instantiates commands from must hold no command logic.

```
Revit ── manifest (revit-ballet.addin) ──► revit-ballet.shell.dll      ShellApplication + generated stubs, ~12 KB, the one DLL Revit loads
                                              │  ShellDispatch.Run("SelectByCategoriesInDocument", commandData, ...)
                                              ▼
                                  AgentRuntimeRegistry.Current          (revit-ballet.agents.abstractions.dll, shared)
                                              │  IAgentRuntime.RunCommand(name, commandData, elements)
                                              ▼
                       the runtime = revit-ballet.dll from %APPDATA%\revit-ballet\hot-reload\<year>\
                       (swapped by POST /v1/admin/reload; falls back to the installed copy)
```

* The shell is the ONLY assembly in the manifest: its `ShellApplication` is the Application entry and loads `revit-ballet.dll` from its own
  folder (`Assembly.LoadFrom` on .NET Framework, the shell's load context on .NET 8) and runs `RevitBalletApplication` from it. To Revit,
  `revit-ballet.dll` is plain library code: one "Unsigned Add-In" prompt, and the same Location, dependency probing and `.update` migration as before.
* `shell/` builds `revit-ballet.shell.dll` into `commands/bin/<year>/` (the installer ships it with the year's files). `shell/gen-stubs.py`
  generates one stub class per `<AddIn Type="Command">` of `installer/revit-ballet.addin`, namespace `RevitBallet.Shell`, copying each
  command's `TransactionMode` from its class in `commands/`. The manifest is the single source of truth: a command entry whose class is
  not in `commands/` fails the build.
* `revit-ballet.dll` still hosts the application logic (`RevitBalletApplication`, started by `ShellApplication`), the HTTP server and `AgentShell`; those, and the shell
  itself, are the only parts that need a Revit restart when they change. Commands, the data grid, `RevitBallet.Core` (net8 years), the
  agent runtime and everything the commands use are reloadable.
* Statics now survive between command runs (they live in the runtime assembly until the next reload), unlike `InvokeAddinCommand`,
  which reloads the assembly on every call.

## Deploy loop

1. `dotnet build commands -c Release -p:RevitYear=<year>`
2. copy `commands/bin/<year>/revit-ballet.dll` (and `RevitBallet.Core.dll` on net48 years only if you accept that it is NOT swapped, see
   docs/vm-testing.md) to `%APPDATA%\revit-ballet\hot-reload\<year>\`
3. `POST /v1/admin/reload` on the agent (`tools/hot-deploy.py` does 1-3 for a target from `~/.config/revit-ballet/bridge.json`).

The next shortcut press, ribbon click or picker run uses the new code.

## When a restart is still needed

* a NEW shortcut-bound or ribbon command (add it to `installer/revit-ballet.addin` and `KeyboardShortcuts-custom.xml`, rebuild: the stub
  is generated);
* changes to `shell/ShellDispatch.cs`, `commands/AgentShell.cs`, `commands/RevitBallet.cs`, `commands/Server.cs`, the contract
  (`agents/abstractions`) or the installer.

Adding a command that is only reachable through `InvokeAddinCommand` (the picker, Q`) never needs a restart: the picker lists every
command class of the loaded runtime.
