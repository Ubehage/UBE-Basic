#!/bin/sh
# win.sh name program.exe [file...] < steps : runs a program with a window in the test VM and brings back pictures.
# Steps, one per line; places are pixels in the client area of the active window:
#   keys TEXT (as SendKeys) | click X,Y | rclick X,Y | dblclick X,Y | move X,Y | drag X1,Y1 X2,Y2 | wait MS | shot NAME
# Pictures and log.txt come in temp/helpwork/station/out/NAME. Look at every picture.
R=$(cd "$(dirname "$0")/../.." && pwd); S="$R/temp/helpwork/station"; n=$1; exe=$2; shift 2
[ -f "$S/ready.txt" ] || { echo "the test station is not running: tell the lead"; exit 1; }
t="$S/$n.tmp"; rm -rf "$t" "$S/out/$n"; mkdir -p "$t"; cp "$exe" "$t/Example.exe"; for f in "$@"; do cp "$f" "$t/"; done; tr -d '\r' > "$t/steps.txt"; mv "$t" "$S/queue/$n.job"
i=0; while [ ! -f "$S/out/$n/log.txt" ]; do sleep 1; i=$((i+1)); [ $i -gt 280 ] && { echo "no answer after 280 s"; exit 1; }; done
cat "$S/out/$n/log.txt"; ls "$S/out/$n"/*.png
