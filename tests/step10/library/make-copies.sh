#!/bin/bash
# make-copies.sh: makes the copies of std-lib that the projects here name, in temp/library (Git ignores it):
#   changed       Space gives dots instead of blanks
#   ændret kopi   the same, in a folder with a blank and a letter that is not ASCII
#   old           Runtime has no StrConcat, as if it were an older version
#   torn          a module file is missing
#   broken        an error in Strings.bas
cd "$(dirname "$0")/../../../temp" || exit 1
lib=../std-lib
mkdir -p library
for c in changed old torn broken "$(printf '\303\246ndret kopi')"; do mkdir -p "library/$c"; cp -r $lib/. "library/$c/"; done
for c in changed "$(printf '\303\246ndret kopi')"; do sed -i 's/Space = StrRepeatUnit(Number, 32)/Space = StrRepeatUnit(Number, 46)/' "library/$c/Strings.bas"; done
sed -i 's/Function StrConcat(/Function StrConcatOld(/' library/old/Runtime.bas
rm library/torn/Strings.bas
sed -i 's/Space = StrRepeatUnit(Number, 32)/Space = StrRepeatUnit(Nummer, 32)/' library/broken/Strings.bas
