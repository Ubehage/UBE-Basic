cd /tmp/si
DISPLAY=:0 XAUTHORITY=$HOME/.Xauthority setsid nohup Xephyr :26 -screen 1000x700 -resizeable -ac >xe.log 2>&1 & echo $! > xe.pid
sleep 1.5
export DISPLAY=:26; unset XAUTHORITY
setsid nohup metacity >mc.log 2>&1 & echo $! > mc.pid
sleep 1; cat xe.pid mc.pid; pgrep -a Xephyr; xdpyinfo | grep -i "dpms\|xfixes\|randr\|xkey"
