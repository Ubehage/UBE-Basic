# The compiler's messages: every program in tests/step1 to step9 with a text of the same name beside it that has "error:" in it must give that text.
#   tests/messages.sh temp/ubec.com [-new] [file...]
# Four at a time, about a minute. It writes the differences, then "messages: all N as expected" or "messages: K of N differ". With -new the texts of the files
# named are written anew: read each of them before you commit it. (step10/copies and step12/bare have scripts of their own.)
cd "$(dirname "$0")/.."
C=$1; shift; new=; [ "$1" = -new ] && new=1 && shift
T=temp/messages; rm -rf "${T:?}"; mkdir -p $T
if [ $# -gt 0 ]; then printf '%s\n' "$@"; else
    grep -l "error:" $(git ls-files 'tests/step[1-9]/*.txt') | while read -r t; do for e in ube vbp bas; do [ -f "${t%.txt}.$e" ] && echo "${t%.txt}.$e" && break; done; done
fi > $T/list
one() {
    o=$2/$(echo "$3" | tr '/' '_'); t=${3%.*}.txt
    timeout 60 "$1" "$3" "$o.exe" 2>&1 | tr -d '\r' | tr '\\' '/' | sed 's/^ubec: made .*/ubec: made it/' > "$o.out"; rm -f "$o.exe"
    if [ -n "$4" ]; then sed 's/$/\r/' "$o.out" > "$t"; elif ! tr -d '\r' < "$t" | tr '\\' '/' | diff - "$o.out" > "$o.diff"; then { echo "== $3"; cat "$o.diff"; } > "$o.wrong"; fi
}
export -f one
xargs -d '\n' -P 4 -I{} bash -c 'one "$@"' one "$C" $T {} "$new" < $T/list
n=$(wc -l < $T/list); k=$(ls $T/*.wrong 2>/dev/null | wc -l)
cat $T/*.wrong 2>/dev/null
if [ "$k" = 0 ]; then echo "messages: all $n as expected"; else echo "messages: $k of $n differ"; exit 1; fi
