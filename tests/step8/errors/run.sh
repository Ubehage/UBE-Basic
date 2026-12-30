cd "$(dirname "$0")/../../.."
# every file here must be refused, with the messages of errors.txt: tests/step8/errors/run.sh temp/ubec.com
for f in LateErr.ube LateErr2.ube LateErr3.bas LateErr4.bas LateErr5.ube; do echo "== $f"; "$1" tests/step8/errors/$f temp/refused.exe; done 2>&1 | tr -d "\r" | tr "\\\\" / | diff tests/step8/errors/errors.txt - && echo "errors same"
