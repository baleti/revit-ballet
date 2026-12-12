#!/usr/bin/env python3
"""Build revit-ballet.dll and hot-deploy it into a RUNNING Revit: no restart, shortcuts included (see docs/shell-addin.md).

    tools/hot-deploy.py [--target NAME] [--year 2024] [--no-build] [--core]

The target is an entry of ~/.config/revit-ballet/bridge.json (same ones as the `revit` CLI): a command that runs a PowerShell
-EncodedCommand on the machine with Revit. Two transports are known: `ssh wsl` (the KSR Windows machine, files via \\\\wsl.localhost) and a
VM `gssh` (files via the run directory's `gcp`). Steps: build -> copy to %APPDATA%\\revit-ballet\\hot-reload\\<year>\\ (previous DLL kept as
.bak-<date>) -> POST /v1/admin/reload on the target's agent -> print the build before and after.
Run it from the worktree of the branch the user actually runs: it deploys exactly what is built there.
"""
import argparse, base64, json, os, pathlib, subprocess, sys, datetime

REPO = pathlib.Path(__file__).resolve().parent.parent


def ps_cmd(shell, script):
    b64 = base64.b64encode(script.encode("utf-16-le")).decode()
    return [a.replace("{b64}", b64) for a in shell]


def run_ps(shell, script, check=True):
    r = subprocess.run(ps_cmd(shell, script), capture_output=True, text=True)
    if check and r.returncode != 0:
        sys.exit(f"hot-deploy: remote PowerShell failed ({r.returncode}):\n{r.stdout}\n{r.stderr}")
    return r.stdout.strip()


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--target")
    ap.add_argument("--year", default="2024")
    ap.add_argument("--no-build", action="store_true")
    ap.add_argument("--core", action="store_true", help="also push RevitBallet.Core.dll (only swapped on net8 years, Revit 2025+)")
    a = ap.parse_args()

    cfg = json.load(open(os.path.expanduser("~/.config/revit-ballet/bridge.json")))
    name = a.target or cfg["default"]
    shell = cfg["targets"][name]["shell"]
    out = REPO / "commands" / "bin" / a.year

    if not a.no_build:
        r = subprocess.run(["dotnet", "build", str(REPO / "commands"), "-c", "Release", f"-p:RevitYear={a.year}"], capture_output=True, text=True)
        if " 0 Error(s)" not in r.stdout:
            sys.exit("hot-deploy: build failed\n" + "\n".join(l for l in r.stdout.splitlines() if " error " in l)[:3000])
    files = [("revit-ballet.dll", out / "revit-ballet.dll")]
    if a.core:
        files.append(("RevitBallet.Core.dll", out / "RevitBallet.Core.dll"))

    # transport
    if shell[:2] == ["ssh", "wsl"]:
        def put(fname, path):
            subprocess.run(["scp", "-q", str(path), f"wsl:/tmp/rbhot-{fname}"], check=True)
            return r"\\wsl.localhost\Debian\tmp\rbhot-" + fname
    elif shell[0] == "ssh" and shell[2].endswith("gssh"):
        host, rundir = shell[1], os.path.dirname(shell[2])
        def put(fname, path):
            with open(path, "rb") as f:
                subprocess.run(["ssh", host, f"cat > {rundir}/rbhot-{fname}"], stdin=f, check=True)
            subprocess.run(["ssh", host, f"{rundir}/gcp {rundir}/rbhot-{fname} GUEST:C:/ci/rbhot-{fname}"], check=True)
            return "C:\\ci\\rbhot-" + fname
    else:
        sys.exit("hot-deploy: unknown transport for target " + name)

    srcs = {f: put(f, p) for f, p in files}
    stamp = datetime.date.today().strftime("%Y%m%d")
    copies = "\n".join(
        f'if (Test-Path "$d\\{f}") {{ Copy-Item "$d\\{f}" "$d\\{f}.bak-{stamp}" -Force }}; Copy-Item "{s}" "$d\\{f}" -Force' for f, s in srcs.items())
    script = f'''$ErrorActionPreference = "Stop"
$d = Join-Path $env:APPDATA "revit-ballet\\hot-reload\\{a.year}"; New-Item -ItemType Directory -Force $d | Out-Null
{copies}
$tok = (Get-Content (Join-Path $env:APPDATA "revit-ballet\\runtime\\network\\token") -Raw).Trim()
$port = (Get-NetTCPConnection -State Listen -OwningProcess (Get-Process Revit | Where-Object {{ $_.Path -like "*Revit {a.year}*" }} | Select -First 1).Id | Where-Object {{ $_.LocalPort -ge 23717 -and $_.LocalPort -le 23817 }} | Select -First 1).LocalPort
function Info {{ (curl.exe -sk -m 30 -H "X-Auth-Token: $tok" "https://127.0.0.1:$port/v1/info" | ConvertFrom-Json).agent }}
"before: $((Info).build)"
$r = curl.exe -sk -m 90 -X POST -H "X-Auth-Token: $tok" "https://127.0.0.1:$port/v1/admin/reload"
$i = Info
"after:  $($i.build) from $($i.loadedFrom)"
if ($r -notmatch '"reloaded":true') {{ "RELOAD FAILED: $r"; exit 1 }}'''
    print(run_ps(shell, script))


if __name__ == "__main__":
    main()
