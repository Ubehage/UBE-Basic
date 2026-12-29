# starts the display :21 with its window manager; their ids go to pids.txt
cd /tmp/clip
DISPLAY=:0 XAUTHORITY=$HOME/.Xauthority setsid nohup Xephyr :21 -screen 1200x800 -ac >xephyr.log 2>&1 </dev/null & echo $! > pids.txt
sleep 2
DISPLAY=:21 setsid nohup metacity >metacity.log 2>&1 </dev/null & echo $! >> pids.txt
sleep 1
