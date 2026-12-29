#!/bin/bash
# check.sh compiler output-folder : what a bare program may not have (README.md). Run from the root of the repository; only the compiler is started.
ube=$1; out=$2; e=tests/step12/bare/errors; failed=0
expect() {                  # expect "exit code" "part of the text" arguments of the compiler...
    local rc=$1 text=$2 got; shift 2
    got=$("$ube" "$@" 2>&1); local r=$?
    if [ $r = $rc ] && [[ "$got" == *"$text"* ]]; then echo "ok     $*"; else echo "WRONG  $* : $r $got"; failed=$((failed + 1)); fi
}
for f in Vars Use; do       # every error at its line
    if diff <("$ube" $e/$f.bas "$out/e.bin" -bare 2>&1 | tr -d '\r' | sed 's/^.*[\\/]//') <(tr -d '\r' < $e/$f.txt); then echo "ok     $f.txt"; else echo "WRONG  $f.txt"; failed=$((failed + 1)); fi
done
expect 2 "only standard modules" $e/Class.ube
expect 2 "ActiveX component" $e/Dll.ube
expect 2 "resources" $e/Resource.ube
expect 2 "ActiveX controls" $e/Control.ube
expect 1 "a multiple of 16" $e/Address.ube
expect 1 "Main1.bas(3): error: UEFI gives Main two addresses" $e/Main1.bas "$out/e.efi" -bare
expect 0 "made" $e/Main1.bas "$out/e.bin" -bare
expect 1 "Main2.bas(3): error: B is a String" $e/Main2.bas "$out/e.bin" -bare
expect 1 "Main3.bas(3): error: Main of a UEFI program" $e/Main3.bas "$out/e.efi" -bare
p=$e/Plain.bas
expect 2 "cannot be an .exe" $p "$out/e.exe" -bare
expect 2 "cannot have -debug" $p "$out/e.bin" -bare -debug
expect 2 "has no -target" $p "$out/e.bin" -bare -target linux
expect 2 "the firmware chooses one" $p "$out/e.efi" -bare -address 0x1000
expect 2 "goes with -bare" $p "$out/e.exe" -address 0x1000
expect 2 "a multiple of 16" $p "$out/e.bin" -bare -address 0x1001
expect 2 "a multiple of 16" $p "$out/e.bin" -bare -address zero
expect 0 "made" $p "$out/e.bin" -bare -address "&H7E00"
[ "$(stat -c %s "$out/e.bin")" = 1 ] && echo "ok     an empty Main is one byte" || { echo "WRONG  an empty Main is not one byte"; failed=$((failed + 1)); }
expect 0 "made" $p "$out/e.efi" -bare
rm -f "$out/e.bin" "$out/e.efi"
echo "failed: $failed"; exit $failed
