# Helpers for driving a warm Revit VM from the host (source this). Needs RUN=<run id of YOUR vm> and uses tests/vm/ci.env.
HERE_GRID=$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)
. "$HERE_GRID/../ci.env"
H2KEY=${CI_HOST2_KEY}; H2=${CI_HOST2}
h2() { ssh -o BatchMode=yes -i "$H2KEY" "$H2" "$@"; }
RD=$CI_VM_DIR/runs/${RUN:?set RUN to the run id of your VM}
# gps: run a powershell snippet in the guest (written to a file first: no quoting trouble)
gps() { local t; t=$(mktemp); printf '%s\n' "$1" > "$t"; gput "$t" C:/ci/_cmd-$$.ps1; rm -f "$t"; gfile C:/ci/_cmd-$$.ps1; }
# put a local file into the guest: gput <local> <guest path like C:/gridlab/x>
gput() { cat "$1" | h2 "cat > $RD/_put-$$.tmp && $RD/gcp $RD/_put-$$.tmp GUEST:$2"; }   # per-process names: two scripts may talk to the VM at once
# run a guest powershell script file already in the guest, with args
gfile() { local f=$1; shift; h2 "$RD/gssh powershell -NoProfile -ExecutionPolicy Bypass -File $f $*"; }
# gjob <local .cs file> [timeout ms]: run a roslyn job in the Revit agent in the guest
gjob() { gput "$HERE_GRID/agent-job.ps1" C:/ci/agent-job.ps1; gput "$1" C:/ci/job.cs; gfile C:/ci/agent-job.ps1 -File C:/ci/job.cs -Timeout ${2:-60000} -Port ${PORT:-$(cat "$HERE_GRID/.port-$RUN" 2>/dev/null || cat "$HERE_GRID/.port" 2>/dev/null || echo 23717)}; }
# gshot <local png>: screenshot of the guest desktop
gshot() { gfile C:/ci/shot.ps1 >/dev/null; h2 "$RD/gcp GUEST:C:/ci/out/desktop.png $RD/desktop-$$.png && cat $RD/desktop-$$.png" > "$1"; }
