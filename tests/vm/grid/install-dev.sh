#!/usr/bin/env bash
# Put the current build of year $YEAR (default 2026) over the INSTALLED add-in of the VM $RUN, restarting that year's Revit.
# Needed once after the stable shell (AgentShell.cs) or the RevitBallet.Core loading rules change; after that tests/vm/quick.sh hot-reloads.
set -euo pipefail
HERE=$(cd "$(dirname "$0")" && pwd); REPO=$(cd "$HERE/../../.." && pwd); . "$HERE/lib.sh"
YEAR=${YEAR:-2026}
( cd "$REPO" && dotnet build commands -c Release -p:RevitYear=$YEAR 2>&1 | grep -E ' error |Error\(s\)' ) | grep -v ' 0 Error' && { echo "BUILD FAILED"; exit 1; } || true
B="$REPO/commands/bin/$YEAR"
for f in revit-ballet.dll RevitBallet.Core.dll; do gput "$B/$f" "C:/ci/$f"; done
gfile C:/ci/revit-down.ps1 -Year $YEAR >/dev/null 2>&1 || true
gput "$HERE/guest/install-dev.ps1" C:/ci/install-dev.ps1
gfile C:/ci/install-dev.ps1 -Year $YEAR
gput "$HERE/../guest/trust-and-sign.ps1" C:/ci/trust-and-sign.ps1
gfile C:/ci/trust-and-sign.ps1 -Years $YEAR
gfile C:/ci/revit-up.ps1 -Year $YEAR
