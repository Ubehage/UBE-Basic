# Tests of error 28, long chains of objects and memory faults (README.md). From the repository's root:
#   bash tests/step3/stack/build.sh compiler folder [-target linux]    builds the programs into the folder
#   bash tests/step3/stack/build.sh check folder                       compares folder/<program>.out (output and errors) with the expected texts
D=tests/step3/stack; T=$2; mkdir -p "$T"
if [ "$1" = check ]; then
  for f in $D/*.txt; do p=$(basename $f .txt); [ -f "$T/$p.out" ] || continue
    tr -d '\r' < "$T/$p.out" | sed 's/at address [0-9A-F]*/at address */; s/1[.]234,57/1,234.57/' | diff --strip-trailing-cr $f - > "$T/$p.diff" && echo "$p same" || { echo "$p DIFFERS"; head -8 "$T/$p.diff"; }; done
  exit
fi
P="Overflow Order LongChain Near Leak28 RecChain Threads28 Wild"; E=.exe
if [ "$4" = linux ]; then P="$P WildThreadL"; E=; else P="$P WildThread RawOver Fibers"; fi
for p in $P; do f=$D/$p.ube; [ -f $f ] || f=$D/$p.bas; "$1" $f "$T/$p$E" $3 $4 < /dev/null 2>&1 | grep -v "^ubec: made" & done; wait
