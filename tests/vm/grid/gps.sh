#!/usr/bin/env bash
# usage: RUN=<vm run id> gps.sh '<powershell snippet>'   - run a snippet in the VM guest (written to a file first, so no quoting trouble)
HERE=$(cd "$(dirname "$0")" && pwd); . "$HERE/lib.sh"; gps "$1"
