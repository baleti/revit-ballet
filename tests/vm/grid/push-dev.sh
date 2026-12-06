#!/usr/bin/env bash
# usage: RUN=<vm run id> [YEAR=2026] push-dev.sh [--build]   - copy the current build (commands + RevitBallet.Core) into the VM's hot-reload folder and reload the running Revit
set -euo pipefail
HERE=$(cd "$(dirname "$0")" && pwd); REPO=$(cd "$HERE/../../.." && pwd); . "$HERE/lib.sh"
YEAR=${YEAR:-2026}; PORT=${PORT:-23717}
[ "${1:-}" = "--build" ] && ( cd "$REPO" && dotnet build commands -c Release -p:RevitYear=$YEAR 2>&1 | grep -E ' error |Error\(s\)' | grep -v ' 0 Error' && { echo "BUILD FAILED"; exit 1; } || true )
B="$REPO/commands/bin/$YEAR"
gput "$B/revit-ballet.dll" C:/ci/rb.dll
gput "$B/RevitBallet.Core.dll" C:/ci/core.dll
gput "$HERE/guest/hot-push.ps1" C:/ci/hot-push.ps1
gfile C:/ci/hot-push.ps1 -Year $YEAR
gput "$HERE/../guest/reload.ps1" C:/ci/reload.ps1
gfile C:/ci/reload.ps1 -Port $PORT
