#!/bin/sh
# Tests the compiler's writer of type libraries: sh tests/step8/typelib/write.sh [the compiler, default temp/ubec.com]
# For each spec of specs.pl our bytes must be those of Windows' own CreateTypeLib2, what Windows and our reader say must agree, and
# every name and GUID must be found. Works in temp/typelib-write. Only files are read and written; nothing is registered.
root=$(cd "$(dirname "$0")/../../.." && pwd); here=$root/tests/step8/typelib; ube=${1:-$root/temp/ubec.com}
work=$root/temp/typelib-write; rm -rf "$work"; mkdir -p "$work/w" "$work/o" "$work/t"; cd "$work" || exit 1
csc=/c/Windows/Microsoft.NET/Framework64/v4.0.30319/csc.exe
for p in Oracle Dump Invoke; do timeout 60 $csc -nologo -warn:0 -platform:x64 "-out:$p.exe" "$(cygpath -w "$here/$p.cs")" || exit 1; done
for p in Write Check; do timeout 100 "$ube" "$(cygpath -w "$here/$p.ube")" $p.exe || exit 1; done
perl "$here/specs.pl" w || exit 1
timeout 100 ./Write.exe "$(cygpath -w "$work/w")" > write.txt || { cat write.txt; exit 1; }
grep -v ' bytes$' write.txt
timeout 100 ./Oracle.exe makeall w o || exit 1
same=0; other=
for f in w/*.tlb; do n=$(basename $f .tlb); if cmp -s $f o/$n.tlb; then same=$((same + 1)); else other="$other $n"; fi; done
echo "$same libraries with the same bytes as Windows makes; others:$other (foreign is expected)"
for f in w/*.tlb; do n=$(basename $f .tlb); echo "$n|$(cygpath -w "$work/w")\\$n.tlb"; done > list.txt
timeout 100 ./Dump.exe list.txt t > dump.txt; grep -v ' types$' dump.txt
timeout 100 ./Check.exe "$(cygpath -w "$work/t")"
for f in t/*.own; do iconv -f UTF-8 -t CP1252 "$f" > own.tmp && mv own.tmp "$f"; done      # (Print # writes UTF-8, compare.pl takes the code page)
perl "$here/compare.pl" t t
timeout 100 ./Oracle.exe check w/*.tlb > check.txt; grep -v ' 0 wrong' check.txt; awk '/ 0 wrong/ { n++; c += $2 } END { print n " libraries with every lookup right, " c " lookups" }' check.txt
timeout 20 ./Invoke.exe w/invoke.tlb
