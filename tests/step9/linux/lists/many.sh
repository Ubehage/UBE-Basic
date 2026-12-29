# many.sh file [sec] : as file.sh for a file of many sequences: 5 programs at once, all reports together in out/fuzz.txt
. "$(dirname "$0")/env.sh"; L=${2:-100}; rm -f out/fuzz.txt "${SH:?}"/q[0-9]*.txt
n=$(perl -e 'open F,$ARGV[0]; local $/; my @s=split /(?=^N )/m,<F>; my $k=0; my $b=""; my $c=0; sub w{return if $b eq ""; open G,">$ARGV[1]/q$k.txt"; print G $b; close G; $k++; $b="";$c=0} for(@s){ my $m=tr/\n//; w() if $c+$m>1200; $b.=$_; $c+=$m} w(); print $k' "$1" "$SH")
cat > "$SH/many.cmd" <<X
@echo off
cd /d C:\\lists
del temp\\lx\\lists\\out\\q*.txt q*.fin 2>nul
copy /y Fuzz.exe Fmany.exe >nul
for /l %%i in (0,5,$((n-1))) do call :five %%i
exit /b
:five
for /l %%d in (0,1,4) do call :one %1 %%d
:w
ping -n 2 127.0.0.1 >nul
for /l %%d in (0,1,4) do call :chk %1 %%d || goto w
exit /b
:one
set /a j=%1+%2
if %j% geq $n exit /b
copy /y %SH%\\q%j%.txt temp\\lx\\lists\\q%j%.txt >nul
start "" /b cmd /c "Fmany.exe file temp/lx/lists/q%j%.txt temp/lx/lists/out/q%j% 0 0 0 q%j% 100 >nul & echo 1 > q%j%.fin"
exit /b
:chk
set /a j=%1+%2
if %j% geq $n exit /b 0
if exist q%j%.fin exit /b 0
exit /b 1
X
sed -i 's/$/\r/' "$SH/many.cmd"
bash win.sh 'copy /y %SH%\many.cmd . >nul
call many.cmd
copy /y temp\lx\lists\out\q*.txt %SH%\ >nul' $L
for i in $(seq 0 $((n-1))); do grep -v compared "$SH/q$i.txt"; done > out/fuzz.txt; echo "$n parts, $(grep -c '^N' out/fuzz.txt) sequences"
