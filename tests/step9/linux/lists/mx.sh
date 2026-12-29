# mx.sh kind : every way to open, change and close (540 sequences), in the VM
. "$(dirname "$0")/env.sh"; perl mxgen.pl $1 a.txt; bash many.sh a.txt ${2:-400}; echo "kind $1"; perl mxsum.pl
