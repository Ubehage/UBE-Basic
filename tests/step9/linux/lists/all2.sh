# all2.sh : the whole comparison, one after the other; the answers go to out/all2.log
. "$(dirname "$0")/env.sh"
echo "== big"; bash big.sh 8 6000 280
echo "== million"; bash perf.sh 1000000 100000 280
for k in 3 2 1 259 2097682 2097683; do echo "== mx $k"; bash mx.sh $k 2>&1 | tail -12 | cut -c1-300; done
echo "== closing"; perl top.pl; bash many.sh a.txt 300; perl td.pl out/fuzz.txt | grep "top[0-9]" | wc -l
for r in "110001 114000 40 31" "120001 124000 40 31" "130001 134000 40 7"; do echo "== combo $r"; LIMIT=85 KIND=combo MAX=1 bash par.sh d $r 0; perl cp.pl out/d-all.txt 8 | cut -c1-420; done
for r in "20001 26000 60 15" "30001 36000 60 11" "40001 46000 60 9" "50001 56000 60 31"; do echo "== list $r"; LIMIT=85 MAX=1 bash par.sh e $r 0; perl cp.pl out/e-all.txt 8 | cut -c1-420; done
for r in "140001 144000 40 31" "150001 154000 40 7"; do echo "== combo with UBE.Edit $r"; EXTRA=ownedit LIMIT=85 KIND=combo MAX=1 bash par.sh g $r 0; perl cp.pl out/g-all.txt 8 | cut -c1-420; done
echo ALLDONE
