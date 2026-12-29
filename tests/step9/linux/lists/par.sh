# par.sh tag from to steps level fixed : 5 at once in the VM (KIND=combo, LIMIT=seconds); shows the reports of what differs
. "$(dirname "$0")/env.sh"; rm -f out/$1-all.txt; t=$1; shift; L=${LIMIT:-300}; n=$(( ($2-$1+5)/5 )); rm -f out/$t[0-7].txt "${SH:?}"/$t[0-7]*.txt
c="copy /y Fuzz.exe F$t.exe >nul
del $t?.fin temp\\lx\\lists\\out\\$t?.txt 2>nul"
for k in 0 1 2 3 4; do a=$(($1+k*n)); c="$c
start \"\" /b cmd /c \"F$t.exe ${KIND:-list} $a $((a+n-1)) $3 $4 $5 $t$k $L $EXTRA >nul & echo 1 > $t$k.fin\""; done
c="$c
set n=0
:w$t
ping -n 3 127.0.0.1 >nul
set /a n+=1
if %n% gtr $(((L+30)/2)) goto x$t
for %%k in (0 1 2 3 4) do if not exist $t%%k.fin goto w$t
:x$t
taskkill /f /im F$t.exe 2>nul
copy /y temp\\lx\\lists\\out\\$t?.txt %SH%\\ >nul
copy /y temp\\lx\\lists\\out\\$t?-last.txt %SH%\\ >nul"
bash win.sh "$c" $((L+60)); mv $SH/$t[0-7]*.txt out/
cat out/$t[0-7].txt | grep -v "0 compared" > out/$t-all.txt; grep sequences out/$t-all.txt | awk '{s+=$4-$2;f+=$5} END {print s " sequences, " f " failed"}'; [ "$MAX" = 1 ] || head -c ${MAX:-7000} out/$t-all.txt
