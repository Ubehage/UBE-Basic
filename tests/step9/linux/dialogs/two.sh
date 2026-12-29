# two boxes and a form in three threads; the threads and files that stay
pkill -x F2; rm -f said.txt
./F2 two >f.txt 2>&1 </dev/null & P=$!; sleep 1; ./xt "m 155 146; d 1; u 1; w 1000"; echo threads $(ls /proc/$P/task | wc -l) files $(ls /proc/$P/fd | wc -l); wmctrl -l
for t in "Main=k 36" "Thread 2=k 29" "Thread 1=k 57" "Thread 1=k 53; k 36" "Thread 2=k 9"; do wmctrl -a "${t%%=*}"; ./xt "w 300; ${t#*=}; w 300"; done
./xt "w 1000"; echo threads $(ls /proc/$P/task | wc -l) files $(ls /proc/$P/fd | wc -l); wmctrl -l; wmctrl -c "Owner form"; sleep 0.5; ps -p $P; cat f.txt said.txt
