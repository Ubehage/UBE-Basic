#!/bin/bash
# check.sh compiler output-folder : the manifest that a program gets from its settings, and the messages.
# Run from the root of the repository; only the compiler is started. What Windows makes of it: Shows*.exe of the output folder, in a VM (expected.txt).
ube=$1 out=$2 t=tests/step7/manifest; mkdir -p "$out"
man() { tr -d '\r' < "$1" | grep -a -A9 '^.*<?xml version' | sed 's/^.*<?xml/<?xml/; /<\/assembly>/{s/<\/assembly>.*/<\/assembly>/;q}'; }
# name, expected exit code, text of the message ("-": none), text in the manifest ("!x": it must not be there, "": there is no manifest, "*": do not look), source, options...
one() {
    local n=$1 rc=$2 say=$3 has=$4 src=$5 got r m bad=; shift 5
    got=$("$ube" "$src" "$out/$n" "$@" 2>&1); r=$?
    [ $r = $rc ] || bad="exit code $r"
    if [ "$say" = - ]; then [[ "$got" == *warning* || "$got" == *error* ]] && bad="$bad message"; else [[ "$got" == *"$say"* ]] || bad="$bad message"; fi
    if [ "$has" != "*" ] && [ $r = 0 ]; then
        m=$(man "$out/$n")
        case "$has" in
        "") [ -z "$m" ] || bad="$bad manifest";;
        !*) [ -n "$m" ] && [[ "$m" != *"${has:1}"* ]] || bad="$bad manifest";;
        *) [[ "$m" == *"$has"* ]] || bad="$bad manifest";;
        esac
    fi
    if [ -z "$bad" ]; then echo "ok     $n"; else echo "WRONG  $n :$bad: $got $m"; fi
}
S=$t/Shows.bas CC=Microsoft.Windows.Common-Controls
sed 's/^Option Explicit/#Set ExecutionLevel="highestavailable"\r\n#Set LongPathAware=Yes\r\nOption Explicit/' $S > "$out/SetLines.bas"
one Shows.exe 0 - $CC $S &
one ShowsClassic.exe 0 - "!$CC" $S -set VisualStyles=0 &
one ShowsAdmin.exe 0 - 'level="requireAdministrator" uiAccess="false"' $S -set ExecutionLevel=requireadministrator &
one ShowsV2.exe 0 - '>PerMonitorV2, PerMonitor<' $S -set DpiAwareness=perMonitorV2 -set LongPathAware=1 &
wait
one ShowsUtf8.exe 0 - '>UTF-8<' $S -set ActiveCodePage=UTF-8 -set HeapType=SegmentHeap &
one ShowsGdi.exe 0 - 'gdiScaling' $S -set GdiScaling=1 -set DpiAwareness=unaware &
one ShowsAll.exe 0 - 'disableWindowFiltering' $S -set HighResolutionScrolling=1 -set PrinterDriverIsolation=1 -set DisableWindowFiltering=1 -set DpiAwareness=system &
one ShowsFile.exe 0 - '!trustInfo' $S -set Manifest=$t/Own.manifest &
wait
one ShowsNone.exe 0 - '' $S -set Manifest=none &
one SetLines.exe 0 - 'level="highestAvailable"' "$out/SetLines.bas" &
one Over.exe 0 - 'level="asInvoker"' "$out/SetLines.bas" -set ExecutionLevel=asInvoker &
one FileAndLines.exe 0 'have no effect' '*' $S -set Manifest=$t/Own.manifest -set UIAccess=1 &
wait
one ManLib.dll 0 - '' $t/ManLib.ube &
one ManStyled.dll 0 - $CC $t/ManLib.ube -set VisualStyles=1 &
one ManAdmin.dll 0 'this library gets the settings of the program' '' $t/ManLib.ube -set ExecutionLevel=requireAdministrator &
one linux 0 - '' $S -target linux -set ExecutionLevel=requireAdministrator &
wait
one level 1 'ExecutionLevel takes asInvoker, highestAvailable, requireAdministrator, not root' '*' $S -set ExecutionLevel=root &
one page 1 'ActiveCodePage takes UTF-8, Legacy' '*' $S -set 'ActiveCodePage=a<b' &
one file 1 'was not found' '*' $S -set Manifest=nowhere.manifest &
one name 1 'there is no setting' '*' $S -set Nonsense=1 &
one ShowsYes.exe 0 - 'longPathAware' $S -set LongPathAware=yes -set VisualStyles=True &
one ShowsNo.exe 0 - "!$CC" $S -set VisualStyles=No &
one yes 1 'VisualStyles takes Yes or No' '*' $S -set VisualStyles=maybe &
wait
sed 's/^ExeName32.*/&\r\nVisualStyles=Yes\r/' $t/ManLib.ube > "$out/ManYes.ube"; cp $t/Thing.cls "$out/"
one ManYes.dll 0 - $CC "$out/ManYes.ube" &
sed 's/Yes/perhaps/' "$out/ManYes.ube" > "$out/ManBad.ube"
one ManBad.dll 1 'VisualStyles takes 0 or 1 (or No, Yes), not perhaps' '*' "$out/ManBad.ube" &
one output 1 'the output is given as the second file name' '*' $S -set ExeName32=x.exe &
wait
