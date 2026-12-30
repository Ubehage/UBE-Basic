# run.sh make : compiles, and gives the program to the VM (nothing runs on this PC)
. "$(dirname "$0")/env.sh"; cd "$T/../../.."
rm -f $T/Fuzz.exe; ./temp/lx/lists/ubec.com temp/lx/lists/Fuzz.bas temp/lx/lists/Fuzz.exe; [ -f $T/Fuzz.exe ] || exit 1
cp $T/Fuzz.exe $SH/; bash $T/win.sh 'copy /y %SH%\Fuzz.exe C:\lists\ >nul || echo NOT COPIED' 30
