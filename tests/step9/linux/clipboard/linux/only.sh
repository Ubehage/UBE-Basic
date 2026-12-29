# ends what is left of this folder's own test rounds (only processes that run in /tmp/clip and are not this one)
for t in 1 2; do for p in $(pgrep -u ube .); do [ "$(readlink /proc/$p/cwd)" = /tmp/clip ] || continue; [ $p = $$ ] || [ $p = $PPID ] && continue
  c=$(tr "\0" " " < /proc/$p/cmdline 2>/dev/null); case "$c" in Xephyr*|metacity*|"bash only.sh"*) continue;; bash\ d*|"timeout "*|./*|python3\ *) echo "ends $p $c"; [ $t = 1 ] && kill $p || kill -9 $p;; esac; done; sleep 1; done
