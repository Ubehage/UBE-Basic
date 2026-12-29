# A form that only waits (start.sh first; clock.so from clock.c): two set clocks, a denied SIGTERM, a SIGTERM
cd /tmp/si; export DISPLAY=:26 DBUS_SYSTEM_BUS_ADDRESS=unix:path=/nowhere
LD_PRELOAD=./clock.so ./Waiting > wait.out 2>&1 & P=$!
sleep 3; ticks() { echo "state, ticks: $(cut -d' ' -f3,14,15 /proc/$P/stat 2>&1)"; }
ticks; sleep 2; ticks; kill -TERM $P; sleep 1; ticks
python3 -c "from PIL import ImageGrab; ImageGrab.grab(xdisplay=\":26\").save(\"wait.png\")"
kill -TERM $P; wait $P; echo "rc $?"; cat wait.out
