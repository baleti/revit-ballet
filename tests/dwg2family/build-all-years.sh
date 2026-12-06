#!/usr/bin/env bash
# Builds commands/ for every supported Revit year (2020-2026); exits 1 if any year fails.
# Run on a machine with the dotnet SDK (set DOTNET_ROOT if the SDK is not on PATH) from a checkout or rsync of the repo.
# A failed year must block pushing that year's dll to a test VM (a stale dll makes later test runs meaningless).
set -u
cd "$(dirname "$0")/../.."
bad=0
for y in 2020 2021 2022 2023 2024 2025 2026; do
  out=$(dotnet build commands -c Release -p:RevitYear=$y 2>&1)
  n=$(echo "$out" | grep -E "[0-9]+ Error\(s\)" | grep -oE "[0-9]+ Error" | grep -oE "[0-9]+")
  if [ "${n:-1}" != "0" ]; then echo "$y FAILED"; echo "$out" | grep -E " error " | sort -u | head -3 | cut -c1-240; bad=1; else echo "$y ok"; fi
done
exit $bad
