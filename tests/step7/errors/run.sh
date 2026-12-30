cd "$(dirname "$0")/../../.."
# every file here must be refused, with the messages of errors.txt: tests/step7/errors/run.sh temp/ubec.com
for f in AppErr.bas AppErr2.bas OptTwice.bas OptAfter.bas OptMore.bas DefTwice.bas DefLate.bas DimLate.bas Explicit.bas OptProject.ube BadProject.ube; do echo "== $f"; "$1" tests/step7/errors/$f temp/refused.exe; done 2>&1 | tr -d "\r" | tr "\\\\" / | diff tests/step7/errors/errors.txt - && echo "errors same"
