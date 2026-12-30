# Tests for the errors that writing the documentation found (README.md). From the repository's root:
#   bash tests/reported/build.sh compiler folder [-target linux]    builds the programs into the folder, and checks what must be refused
#   bash tests/reported/build.sh check folder                       compares their outputs, folder/<program>.out, with expected/
# (StopFlag, LateThreads and RuntimeMemory make threads or change memory, but nothing here shows a window or changes the system.)
P="Syntax Constants Jumps AsmNames TypeInVariant TypeLeak RuntimeMemory LateThreads LateOptional FilterEmpty StopFlag LongName AnyArrays"
D=tests/reported; T=$2; mkdir -p "$T"
if [ "$1" = check ]; then
  for p in $P; do [ $p = AnyArrays ] && [ ! -f "$T/$p.out" ] && continue
    tr -d '\r' < "$T/$p.out" | diff $D/expected/$p.txt - > "$T/$p.diff" && echo "$p same" || { echo "$p DIFFERS"; head -8 "$T/$p.diff"; }; done
  exit
fi
E=.exe; [ "$4" = linux ] && E=
for p in $P; do [ $p = AnyArrays ] && [ "$4" = linux ] && continue          # (a whole array goes to a Declare on Windows only)
  f=$D/$p.ube; [ -f $f ] || f=$D/$p.bas; "$1" $f "$T/$p$E" $3 $4 < /dev/null 2>&1 | grep -v "^ubec: made" & done; wait
for f in SameIndex/Example.ube ExitKind.bas MeInModule.bas LibraryModule.bas OtherLines.vbp; do echo "== $f"; "$1" $D/errors/$f "$T/x$E" $3 $4 < /dev/null; done 2>&1 |
  sed 's/^ubec: made.*/made/' | tr -d '\r' | tr '\\' / | diff $D/errors/errors.txt - && echo "errors same"
