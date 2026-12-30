#!/bin/bash
# run.sh E args: compile the project of that name and run it
cd /c/Users/Ubehage/vscodium/UBE/temp/lx/edit
n=$1; l=${n,,}; shift
printf 'Type=Exe\r\nConsole=Yes\r\nModule=%s; %s.bas\r\nStartup="Sub Main"\r\nName="%s"\r\n' $n $n $n > probe/$l.ube
./ubec.com probe/$l.ube out/$n.exe || exit 1
cd ../../..; timeout ${T:-60} temp/lx/edit/out/$n.exe $*
