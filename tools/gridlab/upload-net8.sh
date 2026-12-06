#!/usr/bin/env bash
# usage: upload-net8.sh <run-dir> [tfm]  - copies the built lab to C:\gridlab\<tfm> in the VM
set -e; HERE=$(cd "$(dirname "$0")" && pwd); RD=$1; TFM=${2:-net8.0-windows}
tar -C "$HERE/Host/bin/Release/$TFM" -cf - . | ssh -i "${CI_HOST2_KEY:?set CI_HOST2_KEY}" "${CI_HOST2:?set CI_HOST2 to user@host}" "rm -rf $RD/lab-up && mkdir -p $RD/lab-up && tar -C $RD/lab-up -xf - && cd $RD && tar -cf lab-up.tar -C lab-up . && $RD/gcp $RD/lab-up.tar GUEST:C:/gridlab-up.tar && $RD/gssh 'Remove-Item C:/gridlab/$TFM -Recurse -Force -ErrorAction SilentlyContinue; New-Item -ItemType Directory -Force C:/gridlab/$TFM | Out-Null; tar -xf C:/gridlab-up.tar -C C:/gridlab/$TFM'"
