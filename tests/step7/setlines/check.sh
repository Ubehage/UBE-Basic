#!/bin/bash
# check.sh compiler output-folder : #Set lines give the same program as the lines of a project file, and the messages of wrong ones.
# Run from the root of the repository; only the compiler is started. byset/SetLines.exe and SetLines are to be run in a VM: expected.txt.
export ube=$1 out=$2 t=tests/step7/setlines
mkdir -p "$out/byset" "$out/byproject"
one() {                     # name, expected exit code, part of the message ("!text": it must not be there), the # lines, options of the compiler...
    local n=$1 rc=$2 text=$3 got r ok=1; printf '%b\r\nSub Main()\r\nEnd Sub\r\n' "$4" > "$out/$n.bas"; shift 4
    [ "${1:-}" = noname ] && { shift; set -- "$out/$n.bas" "$@"; } || set -- "$out/$n.bas" "$out/$n.out" "$@"
    got=$("$ube" "$@" 2>&1); r=$?
    if [ "${text:0:1}" = "!" ]; then [[ "$got" == *"${text:1}"* ]] && ok=0; else [[ "$got" == *"$text"* ]] || ok=0; fi
    if [ $r = $rc ] && [ $ok = 1 ]; then echo "ok     $n"; else echo "WRONG  $n : $r $got"; fi
}
same() {                    # name, file, file
    if cmp -s "$2" "$3"; then echo "ok     $1"; else echo "WRONG  $1 : $2 and $3 differ"; fi
}
"$ube" $t/Lines.bas "$out/byset/SetLines.exe" -target windows > "$out/s1.txt" 2>&1 & "$ube" $t/project/Lines.ube "$out/byproject/SetLines.exe" -target windows > "$out/s2.txt" 2>&1 &
"$ube" $t/Lines.bas "$out/SetLines" -target linux > "$out/s3.txt" 2>&1 & "$ube" $t/project/Lines.ube "$out/Project" -target linux > "$out/s4.txt" 2>&1 &
wait
same windows "$out/byset/SetLines.exe" "$out/byproject/SetLines.exe"; same linux "$out/SetLines" "$out/Project"
# the messages
one unknown 1 '(1): error: there is no setting COLOR' '#Set COLOR="x"' &
one module 1 'needs a project file' '#Set MODULE="A; A.bas"' &
one iconform 1 'needs a project file' '#Set ICONFORM="F"' &
one noeffect 0 'warning: #Set BoundsCheck has no effect' '#Set BoundsCheck=0' &
wait
one nottext 1 'COMPANY takes a text in quotation marks' '#Set COMPANY=5' &
one notnumber 1 'MAJORVER takes a whole number' '#Set MAJORVER="two"' &
one toolarge 1 'a number of the version is 0 to 32767' '#Set MAJORVER=40000' &
one version4 1 'VERSION takes one to three numbers' '#Set VERSION="1.2.3.4"' &
wait
one versionnumber 1 'VERSION takes one to three numbers' '#Set VERSION=2.5' &
one versionpoint 1 'VERSION takes one to three numbers' '#Set VERSION="2."' &
one version1 0 made '#Set VERSION="2"' &
one console 1 'Console takes Yes' '#Set Console=5' &
wait
one unattended 1 'UNATTENDED takes Yes or No' '#Set UNATTENDED="x"' &
one true 0 made '#Set UNATTENDED=True\r\n#Set CONSOLE=False' &
one startup 1 'a program starts in Sub Main' '#Set STARTUP="Form1"' &
one threads 0 'ThreadPerObject is not possible yet' '#Set THREADPEROBJECT=Yes' &
wait
one name 1 'expected a name after #Set' '#Set = "x"' &
one equals 1 'expected = after #Set TITLE' '#Set TITLE "x"' &
one novalue 1 'expected a value after #Set TITLE=' '#Set TITLE=' &
one double 1 'TITLE takes a text' '#Set TITLE=1.5' &
wait
one library 2 'the folder of the standard library' '#Set LIBRARY="nolib"' &
one copy 1 'was not found' '#Set LIBRARYCOPY="Strings.bas; NoFile.bas"' &
one resfile 1 '(1): error:' '#Set RESFILE32="no.res"' &
one condcomp 2 'error: #Set CONDCOMP: ' '#Set CONDCOMP="A = = 1"' &
wait
# what the settings are for: the system, #If, the constants of CONDCOMP, and options that go before them
one forlinux 0 '!no setting' '#If Linux Then\r\n#Set TITLE="a"\r\n#Else\r\n#Set COLOR=1\r\n#End If' -target linux &
one forwindows 1 'no setting COLOR' '#If Linux Then\r\n#Set TITLE="a"\r\n#Else\r\n#Set COLOR=1\r\n#End If' -target windows &
one constant 1 'no setting COLOR' '#Set CONDCOMP="A = 1"\r\n#If A Then\r\n#Set COLOR=1\r\n#End If' &
one option 0 '!no setting' '#Set CONDCOMP="A = 1"\r\n#If A Then\r\n#Set COLOR=1\r\n#End If' -d A=0 &
wait
one noname 2 'write #Set EXENAME="name" in the file' '#Set TITLE="x"' noname &
one named 0 'named.exe' '#Set EXENAME="named.exe"' noname -target windows &
one bare 0 made '#Set BARE=Yes\r\n#Set ADDRESS=&H8000' &
one bareoption 0 made '#Set ADDRESS=&H8000' -bare -address 0x8000 &
one badaddress 1 'not &H8001' '#Set BARE=Yes\r\n#Set ADDRESS=&H8001' &
wait
same bareaddress "$out/bare.out" "$out/bareoption.out"
# in a project #Set lines are left out, with a warning for each
printf 'Type=Exe\r\nModule=M; M.bas\r\nStartup="Sub Main"\r\n' > "$out/P.ube"
printf 'Attribute VB_Name = "M"\r\n#Set COMPANY="x"\r\n#Set ICON="no.ico"\r\nSub Main()\r\nEnd Sub\r\n' > "$out/M.bas"
got=$("$ube" "$out/P.ube" "$out/P.out" 2>&1)
if [[ "$got" == *"write COMPANY in the project file"* && "$got" == *"#Set ICON is for"* && "$got" == *made* ]]; then echo "ok     inproject"; else echo "WRONG  inproject : $got"; fi
