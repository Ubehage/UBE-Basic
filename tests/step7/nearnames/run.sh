# tests/step7/nearnames/run.sh COMPILER [options] : the names of a module itself against the public names of other modules (README.md). Writes what the program says; the last line is "end".
cd "$(dirname "$0")/../../.."; C=$1; shift; T=temp/nearnames; rm -rf "${T:?}"; mkdir -p $T/lib; cp -r std-lib/. $T/lib/
perl tests/step7/nearnames/make.pl $T || exit 1
"$C" $T/NearNames.ube $T/NearNames.exe "$@" < /dev/null && timeout 60 $T/NearNames.exe < /dev/null
