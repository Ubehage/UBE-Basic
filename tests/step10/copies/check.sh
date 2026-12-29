#!/bin/bash
# check.sh compiler output-folder [-target linux] : what a copy cannot do, and what the IDE asks of the compiler (README.md). Run from the root of the
# repository; only the compiler and the console tool CopyTool, which reads and writes files, are started. Accept new answers: ACCEPT=1.
ube=$1; out=$2; shift 2; e=tests/step10/copies; failed=0
same() {                    # same expected-file "what it is" : standard input is the answer
    local got; got=$(tr -d '\r' | sed '/^tests/s/\\/\//g')
    if [ -n "$ACCEPT" ]; then printf '%s\n' "$got" > "$1"; fi
    if diff <(printf '%s\n' "$got") <(tr -d '\r' < "$1") > "$out/diff.txt"; then echo "ok     $2"; else echo "WRONG  $2"; cat "$out/diff.txt"; failed=$((failed + 1)); fi
    rm -f "$out/diff.txt"
}
for f in Refused Lines more/Syntax more/Names more/Unknown more/Old; do
    "$ube" $e/errors/$f.ube "$out/e.com" -target windows -check 2>&1 | grep -v "^ube: " | same $e/errors/$f.txt "$f"
done
for f in Windows Linux Both; do
    for t in windows linux; do "$ube" $e/errors/more/$f.ube "$out/e.com" -target $t -check 2>&1 | grep -v "^ube: "; done | same $e/errors/more/$f.txt "$f"
done
"$ube" $e/tool/CopyTool.ube "$out/CopyTool.com" > /dev/null || { echo "WRONG  CopyTool was not made"; exit 1; }
tool="$out/CopyTool.com"; copy="$out/Copied.bas"; lib=std-lib/Strings.bas; rm -f "$copy"
{
    echo "-- needs"; "$tool" needs $lib Strings sub Left; "$tool" needs $lib Strings sub Len
    echo "-- made"; "$tool" make $lib Strings sub Left "$copy"; "$tool" make $lib Strings sub Right "$copy"; "$tool" make $lib Strings sub Left "$copy"; cat "$copy"
    echo "-- compared"; "$tool" compare $lib "$copy"
    sed -i 's/If Length < 0 Then/If Length < 1 Then/; s/Right.UBE_CopyOf = "[0-9a-f]*"/Right.UBE_CopyOf = "0000000000000000"/; s/ Right = / Right = "R" \& /' "$copy"
    echo "-- Left changed, and Right, whose library text is another now"; "$tool" compare $lib "$copy"
    "$tool" keep $lib sub Right "$copy"; echo "-- Right kept"; "$tool" compare $lib "$copy"
} 2>&1 | same $e/tool/CopyTool.txt "CopyTool"
rm -f "$copy" "$tool" "$out"/e.com
echo "failed: $failed"; exit $failed
