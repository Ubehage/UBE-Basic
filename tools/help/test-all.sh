#!/bin/sh
# test-all.sh [page pattern]: runs the examples in five independent parts at the same time and prints what they say
D=$(cd "$(dirname "$0")" && pwd -W); T=$(mktemp -d); bad=0; pids=
for n in 1 2 3 4 5; do
  powershell -NoProfile -ExecutionPolicy Bypass -File "$D/test-examples.ps1" -Page "${1:-*}" -Part $n/5 > "$T/$n" 2>&1 & pids="$pids $!"
done
for p in $pids; do wait $p || bad=1; done
cat "$T"/*; rm -rf "$T"; exit $bad
