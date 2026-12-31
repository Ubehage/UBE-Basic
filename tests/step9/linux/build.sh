# Builds the test programs of step 9 for Linux and packs them. Usage from the repository's root: bash tests/step9/linux/build.sh [compiler] [folder] [library]
# The programs speak to Windows' own functions through Declares; port.pl leads those to LinApi.bas, which asks std-lib's Linux side instead.
# For that they are built with a copy of std-lib that opens the inner modules LinApi.bas speaks to (their Internal= lines are left out).
U=${1:-builds/ubec.com}; O=${2:-temp/linux-tests}; L=${3:-std-lib}; H=tests/step9/linux; M=vb6-lang/measure
mkdir -p "$O/lib" "$O/pack"; cp "$U" "$O/lib/ubec.com"; cp -r "$L" "$O/lib/"
for p in $(find "$O/lib/std-lib" -name '*.ube'); do perl -ne 'BEGIN { binmode STDIN; binmode STDOUT } print unless /^Internal=(MenuBars|Win32|XScreens|XServer|WinData|XWindows|GdiFonts|GdiText|WinPos|Carry)\b/' "$p" > "$O/p.tmp"; cp "$O/p.tmp" "$p"; done
one() { n=$(basename "$1"); e=${n##*.}; n=${n%.*}; perl $H/port.pl "$1" "$O/src_$n"; mkdir -p "$O/pack/$n"
  "$O/lib/ubec.com" "$O/src_$n/$n.$e" "$O/pack/$n/$n" -target linux -set VisualStyles=0 2>&1 | grep -v ': made'; [ -f "$O/pack/$n/$n" ] || echo "$n: not built"; }
i=0
for p in $M/m135-*/M135Life.vbp $M/m136-*/M136Draw.vbp $M/m138-*/M138Pict.vbp $M/m139-*/M139Boxes.vbp $M/m140-*/M140Frx.vbp $M/m141-*/M141Fonts.vbp $M/m142-*/M142Seen.vbp \
  $M/m144-*/M144ControlArrays.vbp $M/m145-*/M145FrxLists.vbp $M/m146-*/M146Lists.vbp $M/m147-*/M147Seen.vbp $M/m148-*/M148Keys.vbp $M/m149-*/M149Menus.vbp $M/m150-*/M150Mdi.vbp \
  $M/m151-*/M151Drag.vbp $M/m152-*/M152Bars.vbp $M/m153-*/M153OleDrag.vbp tests/step9/forms/FormUse.vbp tests/step9/mdi/MdiUse.vbp \
  tests/step9/righttoleft/RightToLeft.ube; do
  one $p & i=$((i+1)); [ $((i%4)) = 0 ] && wait
done; wait
mkdir -p "$O/pack/Texts"; "$O/lib/ubec.com" tests/step9/righttoleft/texts/Texts.ube "$O/pack/Texts/Texts" -target linux -set VisualStyles=0 2>&1 | grep -v ': made'     # (it needs no Declares)
mkdir -p "$O/pack/MenuEnd"; "$O/lib/ubec.com" $H/menuend/MenuEnd.vbp "$O/pack/MenuEnd/MenuEnd" -target linux -set VisualStyles=0 2>&1 | grep -v ': made'; cp $H/menuend/run.sh "$O/pack/MenuEnd/"
mkdir -p "$O/pack/Activate"; "$O/lib/ubec.com" $H/activate/Activate.vbp "$O/pack/Activate/Activate" -target linux -set VisualStyles=0 2>&1 | grep -v ': made'
for f in $M/m138-pictures/*; do case $f in *.gif|*.png|*.ico|*.bmp|*.jpg|*.wmf|*.emf) cp "$f" "$O/pack/M138Pict/"; mkdir -p "$O/pack/m138-pictures"; cp "$f" "$O/pack/m138-pictures/";; esac; done
for d in M142Seen M147Seen M148Keys M149Menus M150Mdi M151Drag M153OleDrag FormUse MdiUse; do cp $M/m138-pictures/{rgb24.bmp,icons.ico,clear.gif} $M/m138-pictures/shape.* "$O/pack/$d/"; done
cp -r $H/windows $H/run.sh $H/compare.sh "$O/pack/"; cp $H/menuend/expected.txt "$O/pack/windows/MenuEnd.txt"; cp $H/activate/expected.txt "$O/pack/windows/Activate.txt"
for p in RightToLeft texts/Texts; do cp "$(dirname tests/step9/righttoleft/$p)/expected.txt" "$O/pack/windows/$(basename $p).txt"; done
tar --force-local -czf "$O/linux-tests.tgz" -C "$O/pack" .
echo "$O/linux-tests.tgz is ready: unpack it on Linux with a desktop and start run.sh there"
