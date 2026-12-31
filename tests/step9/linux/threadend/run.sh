# run.sh program: what SIGTERM and SIGHUP do to a program with forms (compiler/DESIGN.md "Signals"). Each case is started and gets the signal after 1.5 seconds.
# One line per case: how it must end (exit code; "lives" 4 seconds later), and within how many tenths of a second. The last line must be "wrong 0".
# With "memory" the program takes and frees memory all the time: the signal's handler must not need any (each five times, as it depends on the moment).
# Forms that are asked must hear why: UnloadMode 3 with SIGTERM, 2 with SIGHUP.
p=${1:-./ThreadEnd}; bad=0; sig=TERM; mode=3
now() { date +%s%N; }
# case want least most signals words...
one() { want=$1; least=$2; most=$3; n=$4; shift 4; "$p" "$@" > end.tmp 2>&1 < /dev/null & pid=$!; sleep 1.5
  kill -0 $pid 2>/dev/null || echo "WRONG it ended before the signal"; from=$(now); kill -$sig $pid 2>/dev/null; [ $n = 2 ] && { sleep 0.3; kill -$sig $pid; }
  for i in $(seq 1 200); do kill -0 $pid 2>/dev/null || break; [ $(( ($(now) - from) / 100000000 )) -ge 40 ] && break; sleep 0.05; done
  t=$(( ($(now) - from) / 100000000 ))
  if kill -0 $pid 2>/dev/null; then got=lives; [ $n = 3 ] && { kill -$sig $pid; sleep 0.5; kill -0 $pid 2>/dev/null && got="lives after the second"; }; kill -KILL $pid 2>/dev/null; wait $pid 2>/dev/null; else wait $pid 2>/dev/null; got=$?; fi
  said=$(tr -d '\r' < end.tmp | tr '\n' ';'); m=ok; { [ "$got" = "$want" ] && [ $t -ge $least ] && [ $t -le $most ]; } || m=WRONG
  case "$*" in *slow*) case "$said" in *"gone;"*) ;; *) m=WRONG;; esac;; esac
  case "$said" in *asked*) case "$said" in *"asked $mode;"*) ;; *) m=WRONG;; esac;; *) case "$*" in *stay*|*asks*|*" show"|*hidden|*modal|*slow*) m=WRONG;; esac;; esac
  [ $m = ok ] || bad=$((bad+1)); echo "$m SIG$sig $*: $got after 0.1*$t | $said"; }
for who in one own main; do
  # the forms' thread takes messages: they are asked and the program ends in the ordinary way
  for what in show hidden "show modal"; do one 0 0 10 1 $who $what; done
  one 0 30 40 1 $who show slow
  # it still runs after that, or does not come to asking
  for what in "show events" "show computes" "hidden computes"; do one 143 19 25 1 $who $what; done
  one 143 0 6 2 $who show computes
  one 143 0 6 1 $who none computes
  one 143 0 25 1 $who none box
  # boxes: one thread's box closes with the forms; another thread's stays, and the program ends 2 seconds later
  if [ $who = one ]; then one 0 0 10 1 $who show box; one 1 0 10 1 $who show error; one 1 0 10 1 $who show fault
  # (an error that a worker does not handle comes to Main, which waits for it: its box)
  else one 143 19 25 1 $who show box; if [ $who = main ]; then one 1 0 10 1 main show error; else one 143 19 25 1 own show error; fi; one 143 19 25 1 $who show fault; fi
  # the form says no, or has not answered yet: it lives. The second signal asks again, or ends it
  one lives 39 45 1 $who show events stay
  one lives 39 45 3 $who show asks
done
for i in 1 2 3 4 5; do one 143 19 25 1 one show events memory; one 143 0 6 2 one show memory; one 143 0 6 1 one none memory; done
sig=HUP; mode=2
for who in one own main; do
  one 0 0 10 1 $who show
  one 129 19 25 1 $who show events
  one 129 19 25 1 $who show computes
  one 129 0 6 2 $who show computes
  one lives 39 45 1 $who show events stay
  one lives 39 45 3 $who show asks
done
rm -f end.tmp; echo "wrong $bad"
