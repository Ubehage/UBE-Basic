# Signals in a console program: SIGTERM, SIGTERM denied twice, SIGHUP, an object on another thread, letting go in an event
cd /tmp/si; unset DISPLAY; export DBUS_SESSION_BUS_ADDRESS=unix:path=/nowhere DBUS_SYSTEM_BUS_ADDRESS=unix:path=/nowhere
try() { # arguments, signals...
  rm -f SysInfoLive.txt; ./Live $1 > live.out 2>&1 & P=$!; A=$1; shift; sleep 1
  for s in "$@"; do kill -$s $P; sleep .7; done
  wait $P; echo "== $A / $* : rc $?"; cat live.out
}
try "3" TERM; try "4 deny" TERM TERM; try "3" HUP; try "4 deny" TERM INT; try "3 thread" TERM; try "4 thread deny" TERM; try "4 drop:SessionEnding" TERM
( cd /tmp/si; rm -f SysInfoLive.txt; ./Live 3 deny > live.out 2>&1 & P=$!; sleep 1; kill -TERM $P; kill -TERM $P; kill -HUP $P; wait $P; echo "== three at once: rc $?"; cat live.out )
