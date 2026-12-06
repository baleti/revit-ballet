#!/usr/bin/env bash
# usage: RUN=<vm run id> gjob.sh <job.cs> [timeout ms]   - run a roslyn job in the Revit agent of the VM
HERE=$(cd "$(dirname "$0")" && pwd); . "$HERE/lib.sh"; gjob "$@"
