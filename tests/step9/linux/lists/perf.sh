# perf.sh n sorted [sec] : the times with n items (and n2 in a sorted list), measured in the VM
. "$(dirname "$0")/env.sh"
bash win.sh "copy /y Fuzz.exe Fperf.exe >nul
Fperf.exe perf $1 $2 0 0 0 perf 1 >nul
copy /y temp\\lx\\lists\\out\\perf.txt %SH%\\ >nul" ${3:-120}; cat "$SH/perf.txt"
