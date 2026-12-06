#!/bin/bash
# Get past the Windows console logon of a VM through QMP key presses. Runs ON THE VM HOST.  usage: console-login.sh <qmp-socket>; the current
# password of account User on stdin. Why: the eval baseline's password expires (42 days), so autologon fails with "Your password has expired and
# must be changed" and the vsock ssh relay (started at logon) never comes up. Flow verified 2026-12-05 on a fresh overlay, ~110 s after boot:
#   expired dialog -> OK (Enter) -> form (User / Password / New / Confirm; focus starts on New) -> Shift+Tab to Password -> old, Tab, new, Tab, new
#   -> Enter -> "Your password has been changed" -> OK (Enter) -> logon proceeds.   New password = old + "1"; ci.sh blanks it right after (blank-password.ps1).
SOCK=$1; read -r PW; NEW="${PW}1"
key() { printf '{"execute":"qmp_capabilities"}{"execute":"send-key","arguments":{"keys":[%s]}}' "$1" | socat - UNIX-CONNECT:"$SOCK" >/dev/null 2>&1; sleep 0.25; }
q() { printf '{"type":"qcode","data":"%s"}' "$1"; }
text() { local s=$1 i c; for ((i=0; i<${#s}; i++)); do c=${s:i:1}; case $c in
    [a-z0-9]) key "$(q $c)";; [A-Z]) key "$(q shift),$(q ${c,,})";; :) key "$(q shift),$(q semicolon)";;
    '-') key "$(q minus)";; '.') key "$(q dot)";; '_') key "$(q shift),$(q minus)";; '!') key "$(q shift),$(q 1)";;
    *) echo "console-login: unsupported character at position $i" >&2; exit 2;; esac; done; }
key "$(q ret)"; sleep 3
key "$(q shift),$(q tab)"; text "$PW"; key "$(q tab)"; text "$NEW"; key "$(q tab)"; text "$NEW"
sleep 0.5; key "$(q ret)"; sleep 6; key "$(q ret)"
