# Inheritance (compiler/DESIGN.md "Inheritance"): only std-lib may say Inherits, so the classes go into a copy of std-lib beside a copy of
# the compiler. Usage from the repository's root: bash tests/step9/inherit/run.sh temp/ubec.com
F=temp/inherit; H=tests/step9/inherit
mkdir -p $F && cp -r std-lib $F/ && cp "$1" $F/ && cp $H/T*.cls $H/TLog.bas $F/std-lib/
for c in TBase TMid TLeaf TOther; do printf 'Class=%s; %s.cls\r\n' $c $c; done >> $F/std-lib/UBECore.ube
printf 'Module=TLog; TLog.bas\r\n' >> $F/std-lib/UBECore.ube
$F/$(basename "$1") $H/Inherit.ube $F/inherit.exe | grep -v "made"
timeout 60 $F/inherit.exe < /dev/null | tr -d '\r' | diff - $H/expected.txt && echo "inherit same"
