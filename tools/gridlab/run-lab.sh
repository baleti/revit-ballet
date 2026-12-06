#!/usr/bin/env bash
# usage: run-lab.sh <run-dir-on-host2> <tfm> <rows> [backends]    (build first: dotnet build Host -c Release)
set -euo pipefail
HERE=$(cd "$(dirname "$0")" && pwd); RD=$1; TFM=$2; ROWS=$3; BK=${4:-winforms-dgv,winforms-custom,wpf-custom,webview2,skia}
KEY=${CI_HOST2_KEY:?set CI_HOST2_KEY to the ssh key}; H2=${CI_HOST2:?set CI_HOST2 to user@host}
h2() { ssh -i "$KEY" "$H2" "$@"; }
if [ -z "${NOUPLOAD:-}" ]; then
  tar -C "$HERE/Host/bin/Release/$TFM" -cf - . | h2 "rm -rf $RD/lab-$TFM && mkdir -p $RD/lab-$TFM && tar -C $RD/lab-$TFM -xf - && cd $RD && tar -cf lab-$TFM.tar -C lab-$TFM . && $RD/gcp $RD/lab-$TFM.tar GUEST:C:/gridlab-$TFM.tar"
  h2 "$RD/gssh 'Remove-Item C:/gridlab/$TFM -Recurse -Force -ErrorAction SilentlyContinue; New-Item -ItemType Directory -Force C:/gridlab/$TFM | Out-Null; tar -xf C:/gridlab-$TFM.tar -C C:/gridlab/$TFM'"
fi
cat "$HERE/guest-run.ps1" | h2 "cat > $RD/guest-run.ps1; $RD/gcp $RD/guest-run.ps1 GUEST:C:/gridlab/guest-run.ps1"
h2 "$RD/gssh 'powershell -NoProfile -ExecutionPolicy Bypass -File C:/gridlab/guest-run.ps1 -Tfm $TFM -Backends $BK -Rows $ROWS -Cols ${COLS:-20}'"
mkdir -p "$HERE/results"
h2 "$RD/gssh 'tar -cf C:/gridlab-out.tar -C C:/gridlab/out .' && $RD/gcp GUEST:C:/gridlab-out.tar $RD/out.tar && cat $RD/out.tar" | tar -C "$HERE/results" -xf - 2>/dev/null || true
