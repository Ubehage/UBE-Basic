rm -f said.txt; g='m 155 146; d 1; u 1; w 700'
echo "== box: timers"; ./F2 box >f.txt 2>&1 </dev/null & P=$!; sleep 1; ./xt "$g; k 57; w 300"; wmctrl -c "Owner form"; wait $P; cat said.txt; rm said.txt
echo "== error, stderr a file"; ./F2 error >f.txt 2>&1 </dev/null & P=$!; sleep 1; ./xt "$g"; python3 shot.py f1.png; ps -p $P -o pid,cmd; ./xt "k 36; w 500"; ps -p $P -o pid,cmd; cat f.txt; wait $P; echo rc $?
echo "== error, stderr a pipe"; (./F2 error 2>&1 </dev/null; echo rc $?) | cat & sleep 1; ./xt "$g"; wmctrl -l; 
echo "== error, stderr a terminal";  script -qec ./F2\ error /dev/null </dev/null & sleep 1; ./xt "$g"; wmctrl -l
echo "== error in a thread, /dev/null"; ./F2 terr >/dev/null 2>&1 </dev/null & P=$!; sleep 1; ./xt "$g"; wmctrl -l; python3 shot.py f2.png; ./xt "k 36; w 500"; wmctrl -l; ps -p $P -o pid,cmd; pkill -x F2
echo "== no display"; DISPLAY= ./M1 s/0; echo rc $?;  DISPLAY= ./M1 input; echo rc $?; DISPLAY=:77 ./M1; echo rc $?;  DISPLAY= ./F2 </dev/null; echo rc $?
