# Drawing, fonts, pictures, containers, .frx files (step 9.3), control arrays and lists (9.4): compiles VB6's measuring projects with UBE and compares what they say
# with expected/. The forms stay hidden, so it runs anywhere. Usage from the repository's root:
#   bash tests/step9/drawing/run.sh [compiler] [new]        new: writes expected/ anew
U=${1:-builds/ubec.com}; D=tests/step9/drawing; T=temp/drawing; M=vb6-lang/measure
mkdir -p $T/common && cp $M/common/Report.bas $T/common/ && cp -r $D/png $T/
same() { if [ "$2" = new ]; then cp $T/$1.txt $D/expected/$1.txt; echo "$1 written"; else diff $D/expected/$1.txt $T/$1.txt > $T/$1.diff && echo "$1 same" || { echo "$1 DIFFERS"; head -20 $T/$1.diff; }; fi; }
for m in m136-drawing m138-pictures m139-boxes m140-frx m141-fonts m144-control-arrays m145-frx-lists m146-lists; do
  rm -rf $T/$m; mkdir -p $T/$m
  for f in $M/$m/*; do case $f in *.exe|*.OBJ|*.txt|*.log|*/drawing.bmp|*/pictures.bmp) ;; *) cp $f $T/$m/;; esac; done
  "$U" $T/$m/*.vbp $T/$m/t.exe -set VisualStyles=0 < /dev/null 2>&1 | grep -v "made"
  timeout 100 $T/$m/t.exe < /dev/null | tr -d '\r' | sed -E "s/'[A-Z]:[^']*temp.drawing/'.../" > $T/$m.txt
  same $m "$2"
done
"$U" $D/Pngs.bas $T/Pngs.exe | grep -v "made"; timeout 60 $T/Pngs.exe < /dev/null | tr -d '\r' > $T/Pngs.txt; same Pngs "$2"
