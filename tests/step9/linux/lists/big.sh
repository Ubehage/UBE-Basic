# big.sh lists steps [sec] : many items, the same random changes in both, every item compared
. "$(dirname "$0")/env.sh"
bash win.sh "copy /y Fuzz.exe Fperf.exe >nul
Fperf.exe big $1 $2 0 0 0 perf 1 >nul
copy /y temp\\lx\\lists\\out\\perf.txt %SH%\\ >nul" ${3:-120}; cat "$SH/perf.txt"
