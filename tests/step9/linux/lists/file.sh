# file.sh file [sec] : runs the commands of a file in the VM; out/fuzz.txt, out/pic0.bmp (Windows'), out/pic1.bmp (ours)
. "$(dirname "$0")/env.sh"; cp $1 $SH/cmds.txt; rm -f out/fuzz.txt out/pic?.bmp "${SH:?}/fuzz.txt"
bash win.sh 'copy /y %SH%\cmds.txt temp\lx\lists\cmds.txt >nul
del temp\lx\lists\out\fuzz.txt temp\lx\lists\out\pic?.bmp
Fuzz.exe file temp/lx/lists/cmds.txt temp/lx/lists/out/pic >nul
if errorlevel 1 echo exit %errorlevel%
copy /y temp\lx\lists\out\fuzz.txt %SH%\ >nul
copy /y temp\lx\lists\out\pic?.bmp %SH%\ >nul' ${2:-100}; mv $SH/fuzz.txt $SH/pic?.bmp out/ 2>/dev/null
