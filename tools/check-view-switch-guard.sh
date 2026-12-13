#!/bin/bash
# Regression guard: view-switching commands must go through ActiveViewSwitcher.SetActiveView
# (a raw `uidoc.ActiveView = x` throws "Setting active view is temporarily disabled" when repeated quickly).
# Run by Build.sh; fails the build if the fix is missing or bypassed.
R="$(cd "$(dirname "${BASH_SOURCE[0]}")/.." && pwd)"
C="$R/commands"
fail=0
[ -f "$C/ActiveViewSwitcher.cs" ] || { echo "GUARD: commands/ActiveViewSwitcher.cs is missing (view-switch fix 8232c69 lost)"; exit 1; }
for f in SwitchToLastView SwitchDocument SwitchViewInDocument SwitchViewInSession SwitchViewByHistoryInDocument SwitchViewByHistoryInSession; do
    [ -f "$C/$f.cs" ] || continue
    if grep -nE '\.ActiveView\s*=[^=]' "$C/$f.cs" | grep -v '^\s*[0-9]*:\s*//'; then
        echo "GUARD: $f.cs sets .ActiveView directly; use ActiveViewSwitcher.SetActiveView or RequestViewChange"; fail=1
    fi
done
exit $fail
