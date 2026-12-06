#!/usr/bin/env bash
# usage: RUN=<your vm run id> run-scenario.sh <scenario> [wpf|legacy]   - one grid scenario in the warm VM: a job opens the grid (modal) while a script in the
# interactive session types and clicks; the title checks come from that script, the returned selection from the job.
set -uo pipefail
HERE=$(cd "$(dirname "$0")" && pwd); . "$HERE/lib.sh"
NAME=$1; MODE=${2:-wpf}; SC="$HERE/scenarios/$NAME"
[ -f "$SC.cs" ] || { echo "no scenario $NAME"; exit 2; }
TMP=$(mktemp -d)
{ sed "s/__MODE__/$MODE/" "$HERE/jobs-prelude.cs"; cat "$SC.cs"; } > "$TMP/job.cs"
gput "$HERE/guest/grid-steps.ps1" C:/ci/grid-steps.ps1 || exit 2
gput "$SC.steps.json" C:/ci/steps.json || exit 2
gps "Remove-Item C:/ci/out/grid-steps.log -ErrorAction SilentlyContinue" >/dev/null
gput "$HERE/guest/grid-start.ps1" C:/ci/grid-start.ps1
# close leftovers of an earlier scenario first, and wait for that to finish: it must not race with the window the job is about to open
echo '[{"closeall":1}]' > "$TMP/cleanup.json"; gput "$TMP/cleanup.json" C:/ci/cleanup.json
gps "Remove-Item C:/ci/out/grid-steps.log -ErrorAction SilentlyContinue" >/dev/null
gfile C:/ci/grid-start.ps1 -Steps C:/ci/cleanup.json -Mode $MODE >/dev/null
for i in $(seq 1 20); do gps "if (Select-String -Path C:/ci/out/grid-steps.log -Pattern DONE -Quiet -ErrorAction SilentlyContinue) { 'done' }" 2>/dev/null | grep -q done && break; done
gfile C:/ci/grid-start.ps1 -Mode $MODE >/dev/null
out=$(gjob "$TMP/job.cs" ${JOBMS:-120000} 2>&1)
# modeless scenarios: the job returned at once, the steps run while the grid is open, then an "after" job inspects Revit and closes the grid
if [ -f "$SC.after.cs" ]; then
  for i in $(seq 1 40); do gps "if (Select-String -Path C:/ci/out/grid-steps.log -Pattern DONE -Quiet -ErrorAction SilentlyContinue) { 'done' }" 2>/dev/null | grep -q done && break; done
  { sed "s/__MODE__/$MODE/" "$HERE/jobs-prelude.cs"; cat "$SC.after.cs"; } > "$TMP/after.cs"
  out="$out $(gjob "$TMP/after.cs" 60000 2>&1)"
fi
sleep 2
log=$(gps "Get-Content C:/ci/out/grid-steps.log -ErrorAction SilentlyContinue" 2>&1)
echo "$log" | sed 's/\r$//' | grep -E '^(PASS|FAIL|TITLE|SHOT|DONE)' | sed "s/^/  [$NAME $MODE] /"
echo "  [$NAME $MODE] job: $(echo "$out" | tr '\n' ' ' | cut -c1-300)"
fails=$(echo "$log" | grep -c '^FAIL' || true)
if [ -f "$SC.expect" ]; then
  if echo "$out" | grep -Eq "$(cat "$SC.expect")"; then echo "  [$NAME $MODE] RESULT ok"; else echo "  [$NAME $MODE] RESULT MISMATCH (wanted /$(cat "$SC.expect")/)"; fails=$((fails+1)); fi
fi
# screenshots taken by the script
for f in $(echo "$log" | tr -d '\r' | grep '^SHOT' | awk '{print $3}'); do
  mkdir -p "$HERE/out"; g=${f//\\//}
  h2 "$RD/gcp GUEST:$g $RD/shot.png && cat $RD/shot.png" > "$HERE/out/$NAME-$MODE-${g##*/}"
done
rm -rf "$TMP"
exit $fails
