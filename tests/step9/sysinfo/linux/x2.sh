# activation, deactivation, DisplayChanged and the end of a program with a form
cd /tmp/si; export DISPLAY=:26; rm -f SysInfoLive.txt
./Live 14 "form $1" > live.out 2>&1 & P=$!
sleep 3
xmessage -geometry 300x100+500+300 other & X=$!; sleep 1.5; 
python3 -c "from PIL import ImageGrab; ImageGrab.grab(xdisplay=\":26\").save(\"s1.png\")"
kill $X; sleep 1.5
xmessage -geometry 300x100+500+300 other & X=$!; sleep 1.5; kill $X; sleep 1
kill -TERM $P; sleep 1; kill -0 $P 2>/dev/null && echo "still there"
wait $P; echo "rc $?"; cat live.out
