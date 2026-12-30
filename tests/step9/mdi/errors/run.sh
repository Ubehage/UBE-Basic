# What a project may not have, and a child without an MDI form (no window is shown): bash tests/step9/mdi/errors/run.sh temp/ubec.com
cd "$(dirname "$0")/../../../.."; mkdir -p temp/mdi
for f in TwoMdi ButtonOnMdi NoMdi; do echo "== $f"; "$1" tests/step9/mdi/errors/$f.vbp temp/mdi/$f.com; done 2>&1 < /dev/null | sed 's/^ubec: made.*$/made/' | tr -d '\r' | tr '\\' / > temp/mdi/errors.txt
timeout 20 temp/mdi/NoMdi.com < /dev/null | tr -d '\r' >> temp/mdi/errors.txt
diff tests/step9/mdi/errors/errors.txt temp/mdi/errors.txt && echo "errors same"
