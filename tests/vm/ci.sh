#!/bin/bash
# End-to-end CI against the offline Windows/Revit VM.
#
#   build installer (Build.sh)  ->  fresh qcow2 overlay on the read-only baseline  ->  boot  ->  ssh over vsock
#   ->  trust+sign add-in (throwaway cert)  ->  run the installer silently  ->  per Revit year: start Revit,
#   wait for the revit-ballet server, run tests/vm/checks/*.cs through /roslyn  ->  tear down, delete overlay.
#
# Runs on the dev machine. It drives the VM host over ssh; see docs/vm-testing.md and tests/vm/ci.env.example.
#
# usage: tests/vm/ci.sh [--years "2026 2024"] [--all] [--parallel N] [--serial] [--engines-flag] [--no-build] [--keep] [--gpu] [--installer FILE]
#   --years   Revit years to test (default "2026 2024")        --all       2020..2026 (also checks the installer --engines flag)
#   --parallel N  Revit years run side by side, N at a time (default 2: about 3 GB of RAM each in the 6 GB / 4 vCPU CI VM; set CI_MEM/CI_SMP/CI_PARALLEL for a bigger one)   --serial = --parallel 1
#   --engines-flag  also exercise installer.exe --engines (about 20 s; implied by --all)
#   --hold    prepare the VM (overlay, boot, install, sign, Revit.ini) and leave it running for manual work; prints how to reach and stop it
#   --skip-unit  skip the no-Revit unit tests (tests/host, about 10 s; they run first so a broken core fails before a VM is booted)
#   --no-build  reuse installer/bin/Release/installer.exe      --keep      keep the overlay disk and VM host files
#   Memory ballooning (default on, CI_BALLOON=0 to disable): the VM gets a virtio-balloon device, the Windows driver + stats service from
#             CI_BALLOON_DIR (virtio-win Balloon/w11/amd64 on the VM host) are installed per run, and balloon-autoscale.py shrinks the idle guest and
#             grows it back under load (CI_BALLOON_MIN_MB / CI_BALLOON_FREE_MB), so several VMs fit in one host's RAM. A failure here only warns.
#   --gpu     pass the GPU through (same hardware as the baseline; stop the interactive VM first). Default: no GPU,
#             16G/6 vCPU, so the CI VM can run next to the interactive one. Licence checks may differ without the GPU.
# Exit status = number of failed checks (0 = all green). Evidence for failures lands in tests/vm/artifacts/<run-id>/.
set -uo pipefail
HERE=$(cd "$(dirname "$0")" && pwd)
REPO=$(cd "$HERE/../.." && pwd)
_cid=${CI_CID:-}; _mem=${CI_MEM:-}; _smp=${CI_SMP:-}   # variables given on the command line beat ci.env (several VMs side by side need their own CID)
CI_ENVF=${CI_ENV:-$HERE/ci.env}
if [ -f "$CI_ENVF" ]; then
  # shellcheck source=/dev/null
  . "$CI_ENVF"
fi
[ -n "$_cid" ] && CI_CID=$_cid; [ -n "$_mem" ] && CI_MEM=$_mem; [ -n "$_smp" ] && CI_SMP=$_smp
CI_VM_DIR=${CI_VM_DIR:-/srv/vm/win}
CI_BASELINE=${CI_BASELINE:-baseline-before-revit-ballet.qcow2}
CI_GUEST_KEY=${CI_GUEST_KEY:-'~/.ssh/WinDev2407Eval-revit'}
CI_CID=${CI_CID:-4}
CI_BALLOON=${CI_BALLOON:-1}
CI_BALLOON_DIR=${CI_BALLOON_DIR:-'$HOME/virtio-win/balloon/Balloon/w11/amd64'}   # on the VM host: balloon.inf/.cat/.sys + blnsvr.exe from the virtio-win ISO
CI_BALLOON_FREE_MB=${CI_BALLOON_FREE_MB:-1536}                                    # keep this much guest memory available; reclaim only above it + 1 GB
YEARS="2026 2024"; UNIT=1; HOLD=0; BUILD=1; KEEP=0; GPU=0; PAR=${CI_PARALLEL:-2}; ENGFLAG=0; STAGGER=${CI_STAGGER:-5}
INSTALLER="$REPO/installer/bin/Release/installer.exe"
while [ $# -gt 0 ]; do
  case $1 in
    --years) YEARS=$2; shift;;
    --all) YEARS="2020 2021 2022 2023 2024 2025 2026"; ENGFLAG=1;;
    --parallel) PAR=$2; shift;;
    --serial) PAR=1;;
    --engines-flag) ENGFLAG=1;;
    --no-build) BUILD=0;;
    --skip-unit) UNIT=0;;
    --hold) HOLD=1; YEARS="";;
    --keep) KEEP=1;;
    --gpu) GPU=1;;
    --installer) INSTALLER=$2; shift;;
    -h|--help) sed -n '2,/^set -uo/p' "$0" | sed '$d;s/^# \{0,1\}//'; exit 0;;
    *) echo "unknown option $1" >&2; exit 64;;
  esac; shift
done

: "${CI_HOST2:?set CI_HOST2 in tests/vm/ci.env (see ci.env.example)}"
ID=$(date +%Y%m%d-%H%M%S)
ART="$HERE/artifacts/$ID"; mkdir -p "$ART"
RD="$CI_VM_DIR/runs/$ID"                     # per-run directory on the VM host
SSHO=(-o BatchMode=yes -o ConnectTimeout=15); [ -n "${CI_HOST2_KEY:-}" ] && SSHO+=(-i "$CI_HOST2_KEY")
h2()  { ssh "${SSHO[@]}" "$CI_HOST2" "$@"; }
gps() { h2 "$RD/gssh powershell -NoProfile -ExecutionPolicy Bypass -File C:/ci/$*"; }   # run a staged guest script
log() { printf '%s  %s\n' "$(date +%H:%M:%S)" "$*" | tee -a "$ART/run.log"; }
FAILS=0; : > "$ART/results.txt"
record() { echo "$1" | tee -a "$ART/results.txt"; case $1 in FAIL*) FAILS=$((FAILS+1));; esac; }

cleanup() {
  log "teardown"
  h2 "echo '{\"execute\":\"qmp_capabilities\"}{\"execute\":\"quit\"}' | socat - UNIX-CONNECT:/tmp/qmp-ci-$ID.sock >/dev/null 2>&1; sleep 2; rm -f /tmp/ci-$ID.pid" >/dev/null 2>&1
  if [ "$KEEP" = 1 ]; then log "kept $RD on the VM host (boot it with IMG=runs/$ID/disk.qcow2)"; else h2 "rm -rf $RD" >/dev/null 2>&1; fi
}

# ---- 0. unit tests without Revit (tests/host: queue, timeouts, cancel, sessions, caps, audit log, HTTP routes) --------------------
if [ "$UNIT" = 1 ]; then
  log "unit tests (no Revit)"
  ( cd "$REPO" && dotnet test tests/host -c Release --nologo -v q ) > "$ART/unit.log" 2>&1 || { tail -25 "$ART/unit.log"; log "UNIT TESTS FAILED"; exit 1; }
  log "unit tests: $(grep -E 'Passed!|Failed!' "$ART/unit.log" | tail -1 | sed 's/ - RevitBallet.*//')"
fi

# ---- 1. build -------------------------------------------------------------------------------------------------
if [ "$BUILD" = 1 ]; then
  log "building (Build.sh)"; ( cd "$REPO" && bash Build.sh ) > "$ART/build.log" 2>&1 || { tail -20 "$ART/build.log"; log "BUILD FAILED"; exit 1; }
fi
[ -f "$INSTALLER" ] || { log "installer not found: $INSTALLER"; exit 1; }

# ---- 2. overlay + VM ------------------------------------------------------------------------------------------
if [ "$GPU" = 1 ] && h2 "pgrep -fx 'qemu-system-x86_64 -name revit-win.*' >/dev/null"; then
  log "--gpu needs the GPU, but the interactive VM (revit-win) is running. Shut it down first."; exit 1; fi
trap cleanup EXIT
log "run $ID: years=[$YEARS] gpu=$GPU cid=$CI_CID"
h2 "mkdir -p $RD && qemu-img create -q -f qcow2 -b $CI_VM_DIR/$CI_BASELINE -F qcow2 $RD/disk.qcow2" || { log "overlay creation failed"; exit 1; }
h2 "cat > $RD/env.sh" <<EOF
CID=$CI_CID
GKEY=$CI_GUEST_KEY
EOF
h2 "cat > $RD/gssh && chmod +x $RD/gssh" <<'EOF'
#!/bin/bash
. "$(dirname "$0")/env.sh"; GKEY=${GKEY/#\~/$HOME}
exec ssh -i "$GKEY" -o ProxyCommand="socat - VSOCK-CONNECT:$CID:22" -o StrictHostKeyChecking=no -o UserKnownHostsFile=/dev/null \
  -o LogLevel=ERROR -o BatchMode=yes -o ConnectTimeout=10 "user@vsock$CID" "$@"
EOF
h2 "cat > $RD/gcp && chmod +x $RD/gcp" <<'EOF'
#!/bin/bash
# scp wrapper; an argument starting with GUEST: addresses the guest, e.g. gcp -r GUEST:C:/ci/out /tmp/x
. "$(dirname "$0")/env.sh"; GKEY=${GKEY/#\~/$HOME}
args=(); for a in "$@"; do args+=("${a/#GUEST:/user@vsock$CID:}"); done
exec scp -q -i "$GKEY" -o ProxyCommand="socat - VSOCK-CONNECT:$CID:22" -o StrictHostKeyChecking=no -o UserKnownHostsFile=/dev/null \
  -o LogLevel=ERROR -o BatchMode=yes "${args[@]}"
EOF
h2 "cat > $RD/start-vm.sh" < "$HERE/start-vm.sh"
h2 "cat > $RD/balloon-autoscale.py" < "$HERE/balloon-autoscale.py"
log "booting overlay VM"
h2 "OVMF=${CI_OVMF:-/usr/share/ovmf/OVMF.fd} OVMF_VARS=${CI_OVMF_VARS:-} TMPDIR=${CI_TMPDIR:-/srv/vm/tmp} VM_DIR=$CI_VM_DIR NAME=ci-$ID CID=$CI_CID GPU=$GPU BALLOON=$CI_BALLOON MEM=${CI_MEM:-6G} SMP=${CI_SMP:-4} IMG=runs/$ID/disk.qcow2 bash $RD/start-vm.sh" || { log "VM failed to start"; exit 1; }
# The eval baseline's autologon can fail (expired password): then nothing answers until someone logs on at the console. If a password file
# exists (CI_PASSWORD_FILE, default ~/.config/revit-ballet/vm-password, never in the repo), log on through QMP once, after the boot had 120 s (the expired-password dialog appears about 110 s in).
CI_PASSWORD_FILE=${CI_PASSWORD_FILE:-$HOME/.config/revit-ballet/vm-password}; LOGGED=0
up=0; for n in $(seq 1 60); do
  h2 "$RD/gssh echo up" 2>/dev/null | grep -q up && { up=1; break; }
  if [ "$n" = 24 ] && [ "$LOGGED" = 0 ] && [ -r "$CI_PASSWORD_FILE" ]; then
    log "no ssh after 120 s: console logon through QMP"; LOGGED=1
    h2 "cat > $RD/console-login.sh" < "$HERE/console-login.sh"; h2 "bash $RD/console-login.sh /tmp/qmp-ci-$ID.sock" < "$CI_PASSWORD_FILE"
  fi
  sleep 5
done
[ "$up" = 1 ] || { record "FAIL boot: guest ssh not reachable after 5 min"; exit 1; }
log "guest is up"

# ---- 3. stage + install ---------------------------------------------------------------------------------------
tar -C "$HERE" -cf - guest checks | h2 "mkdir -p $RD/stage && tar -C $RD/stage -xf -"
h2 "cat > $RD/stage/installer.exe" < "$INSTALLER"
h2 "$RD/gssh \"if (Test-Path C:/ci) { Remove-Item C:/ci -Recurse -Force }; New-Item -ItemType Directory C:/ci | Out-Null\""
h2 "$RD/gcp $RD/stage/guest/*.ps1 $RD/stage/guest/*.cs $RD/stage/installer.exe GUEST:C:/ci/ && $RD/gcp -r $RD/stage/checks GUEST:C:/ci/" || { record "FAIL stage: copying files to the guest"; exit 1; }
Y_CSV=${YEARS// /,}
log "installing"
out=$(gps "install.ps1 -Years $Y_CSV"); rc=$?; echo "$out" > "$ART/install.txt"
if [ $rc -ne 0 ]; then record "FAIL install (exit $rc)"; echo "$out" | grep FAIL | sed 's/^/    /'; else record "PASS install"; fi
log "trust + sign"
out=$(gps "trust-and-sign.ps1 -Years $Y_CSV"); rc=$?; echo "$out" > "$ART/sign.txt"
if [ $rc -ne 0 ]; then record "FAIL sign (exit $rc)"; echo "$out" | grep FAIL | sed 's/^/    /'; else record "PASS sign"; fi

if [ "$CI_BALLOON" = 1 ]; then
  # driver + stats service, then the host-side autoscaler (one per VM; exits by itself when the VM quits). Never fails the run.
  mem=${CI_MEM:-6G}; max_mb=$(( ${mem%G} * 1024 )); min_mb=$(( max_mb / 3 )); [ $min_mb -lt 2048 ] && min_mb=2048; [ $min_mb -gt $max_mb ] && min_mb=$max_mb
  if h2 "$RD/gcp -r $CI_BALLOON_DIR GUEST:C:/ci/balloon" && out=$(gps "balloon.ps1 -Dir C:/ci/balloon") && echo "$out" | grep -q "^OK balloon"; then
    h2 "setsid python3 $RD/balloon-autoscale.py --socket /tmp/qmp-ci-$ID.sock --min-free-mb $CI_BALLOON_FREE_MB --headroom-mb 1024 --min-size-mb $min_mb --max-size-mb $max_mb --poll-interval 5 --step-mb 1024 --exit-when-gone > $RD/balloon.log 2>&1 < /dev/null &"
    log "memory ballooning on ($min_mb-$max_mb MB, keeps $CI_BALLOON_FREE_MB MB free; log $RD/balloon.log)"
  else log "WARN balloon driver/service not installed: this VM keeps its full ${mem} of host RAM. $(echo "$out" | grep FAIL | head -2)"; fi
fi

gps "blank-password.ps1" >/dev/null 2>&1   # blank account password: RDP into a held VM needs no prompt
out=$(gps "revit-ini.ps1 -Years $Y_CSV $([ "$GPU" = 0 ] && echo -NoGpu)") || record "FAIL revit-ini setup: $out"

# ---- 4. per-year Revit checks ---------------------------------------------------------------------------------
verdict() {  # stdin = /roslyn JSON response; $1 = expected substring
  python3 -c '
import json,sys
exp=sys.argv[1]
try: r=json.loads(sys.stdin.read())
except Exception as e: print("FAIL bad response: %s" % e); sys.exit(1)
if not r.get("Success"): print("FAIL script error: %s %s" % (r.get("Error"), r.get("Diagnostics"))); sys.exit(1)
o=r.get("Output") or ""
print("PASS" if exp in o else "FAIL expected %r in %r" % (exp, o)); sys.exit(0 if exp in o else 1)' "$1"
}
evidence() {  # $1 = label (evidence lands in $ART/evidence-<label>/; safe when several years fail at once)
  local lbl=$1 dir="$ART/evidence-$1"; mkdir -p "$dir"
  gps "shot.ps1" >/dev/null 2>&1; gps "collect.ps1" >/dev/null 2>&1
  h2 "rm -rf $RD/fetch-$lbl && mkdir -p $RD/fetch-$lbl && $RD/gcp -r GUEST:C:/ci/out $RD/fetch-$lbl/ && tar -C $RD/fetch-$lbl/out -cf - ." | tar -C "$dir" -xf - 2>/dev/null
  [ -f "$dir/desktop.png" ] && mv -f "$dir/desktop.png" "$ART/desktop-$lbl.png"
}

# One Revit year from start to finish. Several run at once (own results file, own evidence, only its own Revit process is touched).
run_year() {
  local y=$1 R="$ART/results-$1.txt" out rc port v1 resp v n exp c
  : > "$R"
  rec() { echo "$1" | tee -a "$R"; }
  log "Revit $y: starting"
  out=$(gps "revit-up.ps1 -Year $y"); rc=$?
  port=$(echo "$out" | sed -n 's/.*PORT=\([0-9]*\).*/\1/p' | head -1)
  if [ -z "$port" ]; then rec "FAIL $y startup: $(echo "$out" | tail -1)"; evidence "$y-startup"; gps "revit-down.ps1 -Year $y" >/dev/null 2>&1; return; fi
  log "Revit $y: server on port $port"
  for c in "$HERE"/checks/*.cs; do
    n=$(basename "$c" .cs); exp=$(sed "s/{YEAR}/$y/" "$HERE/checks/$n.expect")
    resp=$(h2 "$RD/gssh powershell -NoProfile -ExecutionPolicy Bypass -File C:/ci/query.ps1 -Port $port -File C:/ci/checks/$n.cs")
    echo "$resp" > "$ART/$y-$n.json"
    v=$(printf '%s' "$resp" | verdict "$exp")
    case $v in PASS*) rec "PASS $y $n";; *) rec "FAIL $y $n: ${v#FAIL }";; esac
  done
  # /v1 agent API battery (guest/v1-tests.ps1 prints PASS/FAIL lines)
  v1=$(gps "v1-tests.ps1 -Port $port -Year $y" 2>&1); echo "$v1" > "$ART/$y-v1.txt"
  if ! echo "$v1" | grep -q -E '^(PASS|FAIL)'; then rec "FAIL $y v1: no results: $(echo "$v1" | tail -1)"; fi
  while IFS= read -r line; do case $line in PASS*|FAIL*) rec "${line%% *} $y v1:${line#* }";; esac; done <<< "$v1"
  grep -q '^FAIL' "$R" && evidence "$y"
  gps "revit-down.ps1 -Year $y" >/dev/null 2>&1
  log "Revit $y: done"
}

if [ "$HOLD" = 1 ]; then
  trap - EXIT
  log "VM held. Run id $ID, CID $CI_CID. Guest shell:   ssh <host2> $RD/gssh '<powershell>'    copy:   ssh <host2> $RD/gcp <files> GUEST:C:/ci/"
  log "Stop it with:   ssh <host2> 'echo {\"execute\":\"qmp_capabilities\"}{\"execute\":\"quit\"} | socat - UNIX-CONNECT:/tmp/qmp-ci-$ID.sock; rm -rf $RD'"
  exit 0
fi
gps "token.ps1" >/dev/null 2>&1   # one shared token up front, so sessions started together do not race to create it
log "Revit years: $YEARS (up to $PAR at a time)"
for y in $YEARS; do
  while [ "$(jobs -rp | wc -l)" -ge "$PAR" ]; do wait -n; done   # sliding window: start the next year as soon as one finishes
  run_year "$y" &
  sleep "$STAGGER"   # Revit servers pick their port at start-up; spacing the launches keeps two from choosing the same one
done
wait
for y in $YEARS; do cat "$ART/results-$y.txt" >> "$ART/results.txt" 2>/dev/null; done

# installer --engines flag (Revit is stopped by now); uses the first year of the run
if [ "$ENGFLAG" = 1 ]; then
  fy=${YEARS%% *}
  ef=$(gps "engines-flag.ps1 -Year $fy" 2>&1); echo "$ef" > "$ART/engines-flag.txt"
  if ! echo "$ef" | grep -q -E '^(PASS|FAIL)'; then record "FAIL engines-flag: no results: $(echo "$ef" | tail -1)"; fi
  while IFS= read -r line; do case $line in PASS*|FAIL*) record "$line";; esac; done <<< "$ef"
fi
FAILS=$(grep -c '^FAIL' "$ART/results.txt")

echo; log "results ($ART/results.txt):"; cat "$ART/results.txt"
[ "$FAILS" = 0 ] && log "ALL GREEN" || log "$FAILS FAILED"
exit "$FAILS"
