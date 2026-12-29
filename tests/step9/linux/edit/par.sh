# par.sh seed count steps kinds...: a run for each kind at once (at most 3), in parts of 40 scripts (Windows' own box ends the program now and then)
cd /c/Users/Ubehage/vscodium/UBE; s=$1; n=$2; k=$3; shift 3; i=0; end=$((SECONDS+${T:-110}))
part(){ : > temp/lx/edit/out/p$1.txt; for ((q=s;q<s+n && SECONDS<end;q+=40)); do timeout 60 temp/lx/edit/out/E.exe fuzz $q 40 $k $2 >> temp/lx/edit/out/p$1.txt 2>&1 || echo "part $q ended" >> temp/lx/edit/out/p$1.txt; done; }
for q in "$@"; do i=$((i+1)); part $i "$q" & done; wait
i=0; for q in "$@"; do i=$((i+1)); echo "=== $q"; grep -a " steps in\|ended" temp/lx/edit/out/p$i.txt | awk '/ended/{e++} /steps/{a+=$1;b+=$4;c+=$6} END{print a" steps "b" scripts "c" differ "e+0" parts ended"}'; grep -av " steps in\|ended" temp/lx/edit/out/p$i.txt | head -${H:-40} | cut -c1-600; done
