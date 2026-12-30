# bash run.sh [program]: the program once for each way; one signal (timeout's) ends those that do not end by themselves. 124: that ended it, 137: it had to be killed.
p=${1:-./MenuEnd}; rm -f results.txt
for m in plain bar sub popup box modal ask input; do timeout --foreground -k 4 4 "$p" $m; echo "  ended with $?" >> results.txt; done 2> /dev/null
for m in unload unloadsub unloadpopup away esc; do timeout --foreground -k 4 15 "$p" $m; echo "  ended with $?" >> results.txt; done 2> /dev/null
