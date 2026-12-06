#!/usr/bin/env bash
# usage: RUN=<vm run id> gshot.sh <local.png>   - screenshot of the VM desktop
HERE=$(cd "$(dirname "$0")" && pwd); . "$HERE/lib.sh"; gshot "$1"
