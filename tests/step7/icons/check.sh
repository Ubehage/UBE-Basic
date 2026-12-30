#!/bin/bash
# check.sh compiler output-folder : a program with each icon file, and the wrong lines (README.md). Run from the root of the repository; only the compiler is started.
export ube=$1 out=$2 t=tests/step7/icons
one() {                     # name, expected exit code, part of the message, the # line, options of the compiler...
    local n=$1 rc=$2 text=$3 got r; printf '%s\r\nSub Main()\r\n    MsgBox "x"\r\nEnd Sub\r\n' "$4" > "$out/$n.bas"; shift 4
    got=$("$ube" "$out/$n.bas" "$out/$n.exe" "$@" 2>&1); r=$?
    if [ $r = $rc ] && [[ "$got" == *"$text"* ]]; then echo "ok     $n"; else echo "WRONG  $n : $r $got"; fi
}
root=$(pwd -W 2>/dev/null || pwd)
for f in $t/*.png $t/*.bmp $t/*.icns $t/*.cur; do
    n=$(basename $f)
    [ $n = broken.png ] || one $n 0 made "#Set ICON=\"$root/$f\"" -target windows &
    [ $(jobs -r | wc -l) -lt 5 ] || wait -n
done
wait
one missing 1 '(1): error: the icon file' '#Set ICON="nofile.ico"' -target windows &
one broken 1 'is a broken PNG file' "#Set ICON=\"$root/$t/broken.png\"" -target windows &
one text 1 'is not an icon that can be used' "#Set ICON=\"$root/$t/text.ico\"" -target windows &
one empty 1 'names no file' '#Set ICON=""' -target windows &
one number 1 'in quotation marks' '#Set ICON=5' &
wait
one color 1 'there is no setting COLOR' '#Set COLOR="x"' &
one more 1 "unexpected 'b'" '#Set ICON="a" b' &
one linux 0 made '#Set ICON="nofile.ico"' -target linux &
one off 0 made $'#If False Then\r\n#Set ICON="nofile.ico"\r\n#End If' -target windows &
wait
printf '#Set ICON="nofile.ico"\r\nSub Main()\r\nEnd Sub\r\n' > "$out/bare.bas"
if "$ube" "$out/bare.bas" "$out/bare.bin" -bare > /dev/null 2>&1; then echo "ok     bare"; else echo "WRONG  bare"; fi
