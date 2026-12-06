#!/usr/bin/env bash
# usage: RUN=<your vm run id> run-matrix.sh [--modes "wpf legacy"] [years...]
# For each Revit year: stop Revit, put the current build over that year's installed add-in (signed with the throwaway cert), start that year's Revit,
# run every grid scenario (or only SCENARIOS="a b"), stop Revit. Default years 2026 2025 2024 2023 2022 2021 2020. Results: one summary line per year at the end.
set -uo pipefail
HERE=$(cd "$(dirname "$0")" && pwd)
MODES="wpf"; YEARS=()
while [ $# -gt 0 ]; do case $1 in --modes) MODES=$2; shift;; *) YEARS+=("$1");; esac; shift; done
[ ${#YEARS[@]} = 0 ] && YEARS=(2026 2025 2024 2023 2022 2021 2020)
. "$HERE/lib.sh"
summary=()
for y in "${YEARS[@]}"; do
  echo "=== Revit $y"
  gfile C:/ci/revit-down.ps1 >/dev/null 2>&1 || true            # every Revit: one at a time keeps the small VM comfortable
  out=$(YEAR=$y bash "$HERE/install-dev.sh" 2>&1); echo "$out" | tail -3
  port=$(echo "$out" | grep -o 'PORT=[0-9]*' | tail -1 | cut -d= -f2)
  if [ -z "$port" ]; then summary+=("$y: Revit did not start"); continue; fi
  echo "$port" > "$HERE/.port-$RUN"
  res=$(PORT=$port bash "$HERE/run-all.sh" --no-reload --modes "$MODES" ${SCENARIOS:-} 2>&1); echo "$res"
  n=$(echo "$res" | grep -c 'RESULT ok'); bad=$(echo "$res" | grep -c 'RESULT MISMATCH\|FAIL'); summary+=("$y: $n scenarios ok, $bad problems")
done
rm -f "$HERE/.port-$RUN"
echo; echo "=== matrix"; printf '%s\n' "${summary[@]}"
