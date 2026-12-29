# compare.sh names: each results.txt beside what the same program gives on Windows (windows/Name.txt), without what must differ:
# the head line, the decimal sign, places and sizes that depend on the window manager's frames. The differences go to Name/differences.txt.
f() { tr -d '\r' < "$1" | sed -E '1{/measuring run/d}; s/([0-9]),([0-9])/\1.\2/g; s/ client [^ ]*//; s/-?[0-9]*[.]-?[0-9]* [0-9]*x[0-9]*//g; s/Resize\([0-9]*x[0-9]*\)/Resize/g; s/ in [0-9]*x[0-9]*//g'; }
for n in "$@"; do f windows/$n.txt > a.tmp; f $n/results.txt > b.tmp; diff a.tmp b.tmp > $n/differences.txt; echo "$n: $(grep -c '^>' $n/differences.txt) of $(wc -l < a.tmp) lines differ"; done
