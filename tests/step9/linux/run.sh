# On Linux, in the unpacked folder, with a desktop (DISPLAY): bash run.sh [names]. Without names all of them.
# The programs of the first list only have hidden forms and run at the same time; those of the second one move the mouse and press keys: hands off
# (about ten minutes). Then compare.sh tells the differences from Windows.
cd "$(dirname "$0")"
# (a key held by a test must not repeat by itself when the PC stands still for half a second)
command -v xset > /dev/null && { xset r off; trap 'xset r on' EXIT; }
hidden="M135Life M136Draw M138Pict M139Boxes M140Frx M141Fonts M144ControlArrays M145FrxLists M146Lists M152Bars"
seen="FormUse MdiUse M142Seen M147Seen M148Keys M149Menus MenuEnd Activate M150Mdi M151Drag M153OleDrag RightToLeft Texts"
all=${*:-$hidden $seen}
go() { chmod +x "$1/$1"; (cd "$1"; ln -sf "$1" "$1.exe"; rm -f results.txt; timeout 240 "./$1" > out.txt 2>&1 < /dev/null; echo "$1: ended with $?"; [ -f results.txt ] || cp out.txt results.txt); }
for n in $hidden; do case " $all " in *" $n "*) go $n & esac; done; wait
desk=$(xdg-user-dir DESKTOP 2>/dev/null)
dropped() { [ -d "$desk" ] && find "$desk" -maxdepth 1 -type f -name 'dropped text*.txt' | sort; }
dropped > dropped.tmp
for n in $seen; do case " $all " in *" $n "*)
  if [ $n = MenuEnd ]; then chmod +x $n/$n; (cd $n; bash run.sh); echo "$n: done"; else go $n; fi;; esac; done
# (the desktop makes files of the texts that M153OleDrag drops there: those of this run go)
dropped | comm -13 dropped.tmp - | while read -r f; do rm -f "$f"; done; rm -f dropped.tmp
bash compare.sh $all
