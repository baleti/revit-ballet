#!/usr/bin/env bash
# usage: RUN=<vm run id> run-all.sh [--no-reload] [--modes "wpf legacy"] [scenario ...]   hot-reloads the current build, then runs the scenarios in each mode
set -uo pipefail
HERE=$(cd "$(dirname "$0")" && pwd)
RELOAD=1; MODES="wpf legacy"; YEAR=${YEAR:-2026}; SC=()
while [ $# -gt 0 ]; do case $1 in --no-reload) RELOAD=0;; --modes) MODES=$2; shift;; --year) YEAR=$2; shift;; *) SC+=("$1");; esac; shift; done
[ ${#SC[@]} = 0 ] && SC=($(ls "$HERE/scenarios"/*.cs | xargs -n1 basename | sed 's/\.cs$//'))
if [ $RELOAD = 1 ]; then bash "$HERE/../quick.sh" --run "$RUN" --year "$YEAR" --no-unit 2>&1 | grep -E "BUILD|FAILED|checks:" ; fi
fail=0
for s in "${SC[@]}"; do
  for m in $MODES; do
    [ -f "$HERE/scenarios/$s.only-$m" ] && continue 2>/dev/null
    only=$(cat "$HERE/scenarios/$s.only" 2>/dev/null || true); [ -n "$only" ] && [ "$only" != "$m" ] && continue
    bash "$HERE/run-scenario.sh" "$s" "$m"; fail=$((fail + $?))
  done
done
echo "grid scenarios: $fail failure(s)"
exit $fail
