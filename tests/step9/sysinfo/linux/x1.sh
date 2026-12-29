# the X server's notices: x1.sh, with a server of its own (start.sh)
cd /tmp/si; export DISPLAY=:26; rm -f SysInfoLive.txt
./Live ${1:-16} $2 > live.out 2>&1 & P=$!
sleep 2
echo "--clip"; python3 xside.py clip 1; sleep .5
echo "--glass on, off"; python3 xside.py glass 1; sleep 1
echo "--layout"; setxkbmap de; sleep .5; setxkbmap de; sleep .5; setxkbmap us,dk; sleep .5
echo "--screen"; xrandr --size 800x600 2>/dev/null; sleep .7;  xrandr --size 1024x768 2>/dev/null; sleep .7
echo "--theme (A, B, the same B with another blink time, C, gone)"; python3 xside.py theme 0 A B B C; sleep .5
wait $P; echo "rc $?"; cat live.out
