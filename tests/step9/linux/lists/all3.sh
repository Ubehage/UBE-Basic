# all3.sh : the shorter comparison of the final files; the answers go to out/all3.log
. "$(dirname "$0")/env.sh"
md5sum Fuzz.exe; bash file.sh two.txt; echo "fixed cases that differ: $(perl td.pl out/fuzz.txt | wc -l)"
echo "== big"; bash big.sh 4 6000 280
for k in 3 2 1 259 2097682 2097683; do echo "== mx $k"; bash mx.sh $k 2>&1 | tail -1; done
echo "== closing"; perl top.pl; bash many.sh a.txt 300; perl td.pl out/fuzz.txt | grep "top[0-9]" | wc -l
for r in "310001 314000 40 31" "320001 324000 40 7"; do echo "== combo $r"; LIMIT=85 KIND=combo MAX=1 bash par.sh d $r 0; perl cp.pl out/d-all.txt 8 | cut -c1-420; done
for r in "330001 336000 60 15" "340001 346000 60 31"; do echo "== list $r"; LIMIT=85 MAX=1 bash par.sh e $r 0; perl cp.pl out/e-all.txt 8 | cut -c1-420; done
echo ALLDONE
