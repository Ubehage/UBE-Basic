# win.sh 'command lines' [sec] : runs them in the VM "UBE Build W11", in C:\lists (watch.cmd waits there for go*.cmd); %SH% is the folder $SH here
. "$(dirname "$0")/env.sh"; n=$$
{ printf '@echo off\n%s\n' "$1"; } | sed 's/$/\r/' > "$SH/r$n.cmd"; echo $n > "$SH/go$n.txt"
for i in $(seq 1 ${2:-100}); do sleep 1; if [ -f "$SH/done$n.txt" ]; then cat "$SH/out$n.txt"; rm -f "${SH:?}/done$n.txt" "${SH:?}/out$n.txt" "${SH:?}/r$n.cmd"; exit 0; fi; done
echo "NOT DONE after ${2:-100} s"; echo 1 > "$SH/kill.txt"; exit 1
