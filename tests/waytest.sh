# The library starts code of the program in one way: between Carry.EventComes and Carry.EventGone (compiler/DESIGN.md "One way in"). This counts the places that find or call
# a handler: the compiler's RaiseEvent, and the one for COM.   tests/waytest.sh
# It says "way in: as expected", or what changed: put EventComes and EventGone around it, or write it down here.
cd "$(dirname "$0")/.."
count() { # NUMBER FILE PATTERN WHY
    local n; n=$(tr -d '\r' < "$2" | grep -v "^ *'" | sed "s/ '.*//" | grep -cE "$3")
    [ "$n" = "$1" ] || { echo "$2: $n times $3, not $1 ($4)"; bad=1; }
}
none() { # PATTERN FILES.. : in no other file
    local p=$1 f; shift
    for f in $(grep -lrE "$p" std-lib compiler --include='*.bas' --include='*.cls' --include='*.ctl' --include='*.frm'); do case " $* " in *" $f "*) ;; *) echo "$f: $p"; bad=1;; esac; done
}
bad=
none '\bEvNext(Outer)?\b' std-lib/Runtime.bas compiler/CodeGen.cls
none '\bLateHandle\b' std-lib/Late.bas std-lib/SysCom.bas
none '\bServe\(' std-lib/SysCom.bas std-lib/lin-lib/SysEvents.bas
none '\bEventComes\b' std-lib/Carry.bas std-lib/SysCom.bas compiler/CodeGen.cls compiler/ComTypes.cls
count 2 compiler/CodeGen.cls '"EvNext' 'GenRaise: an object, and a form or control with its own handlers'
count 1 std-lib/SysCom.bas '^ +LateHandle ' 'Serve'
count 5 std-lib/SysCom.bas '[^A-Za-z]Serve\(' 'its own line, ServeCarried, ComInvoke and SinkInvoke without threads, and ComEvent, which starts a procedure of the library'
count 1 compiler/ComTypes.cls 'EventComes' 'a class of the program behind an interface of COM'
[ -z "$bad" ] && echo "way in: as expected" && exit 0
echo "way in: the program is started in new places (or no more in old ones)"; exit 1
