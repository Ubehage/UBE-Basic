# LowMemory: a small program in a memory limit of its own waits for memory for a few seconds; the machine itself has plenty
cd /tmp/si; export XDG_RUNTIME_DIR=/run/user/$(id -u); unset DISPLAY; rm -f SysInfoLive.txt
./Live 9 > live.out 2>&1 & P=$!
sleep 1; cat /proc/pressure/memory
timeout 6 systemd-run --user --scope -q -p MemoryHigh=30M -p MemorySwapMax=0 timeout 4 python3 -c "
b = []
for i in range(400): b.append(bytearray(b'x' * 262144))
"
cat /proc/pressure/memory; wait $P; echo "rc $?"; cat live.out
