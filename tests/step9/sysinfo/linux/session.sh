# logind and the session, on a private bus: session.sh [arguments of SysInfoLive]
cd /tmp/si; unset DISPLAY; export XDG_SESSION_ID=nosuch; rm -f SysInfoLive.txt live.out bus
dbus-daemon --session --nofork --address=unix:path=/tmp/si/bus & B=$!
sleep .5; export DBUS_SESSION_BUS_ADDRESS="unix:path=/nowhere;unix:path=/tmp/si/bus,guid=1" DBUS_SYSTEM_BUS_ADDRESS=unix:path=/tmp/si/bus
DBUS_SESSION_BUS_ADDRESS=unix:path=/tmp/si/bus python3 logind.py >> live.out 2>&1 & L=$!
sleep .8; $T ./Live ${1:-10} "$2" >> live.out 2>&1 & P=$!
sleep 4; echo "descriptors: $(ls /proc/$P/fd | wc -l)"
wait $L; kill $B; sleep .3; echo "threads, state, ticks: $(cut -d' ' -f3,14,15,20 /proc/$P/stat)"; sleep 1;  echo "after 1 s without a bus: $(cut -d' ' -f3,14,15,20 /proc/$P/stat 2>&1)"
wait $P; echo "rc $?"; cat live.out
