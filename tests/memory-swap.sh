#!/bin/bash
# Tests on Linux that the compiler's memory bound counts the swap and is taken again before the compiler gives up
# (0.0.297, LANGUAGE.md "Linux"). The sizes depend on the machine, so no case can set them: this script reads
# /proc/meminfo before each part and writes programs whose String constants take about 80 MB each (K19, then L1 ... Ln,
# each K19 and one more character, all kept while the next is worked out; the program itself is small, its Main returns
# Len(K0) = 80). The bound it tests (host/linux/modHost64.bas, BoundMemory and MemoryRoom): the room is the free memory
# and swap (MemAvailable + SwapFree) less a reserve of MemTotal/32, but never less than half of what is free.
# 1. Swap counts: constants that need more than the memory the machine has free (MemAvailable) but less than the bound:
#    the program must be made, as on Windows, where the commit limit counts the page file (0.0.297 before its fix round
#    gave "There is not memory enough" here). Needs a bound at least 512 MB above MemAvailable, so free swap of 512 MB
#    more than the reserve.
# 2. Taken again: a hold (2 GB, or the reserve and 1 GB when that is more) is written to /dev/shm before the compile
#    starts and removed once the compiler has taken its bound, and the constants need more than the bound with the hold
#    and less than the bound without (half the hold from each): the compiler runs out of memory under its first bound,
#    finds more free memory, starts the compile once more and makes the program, and says nothing. That it was started
#    once more is seen in its environment as the kernel keeps it (/proc/<pid>/environ): the compiler started again
#    has UBE_MEMORY_RETRY there (it takes the mark out of its own environment, so a user sees nothing of it).
# 3. The same with the hold kept until the compile ends: nothing more becomes free, so the compiler gives its message
#    "There is not memory enough to work out the value of L<n>" (exit code 1), once, and is not started again.
# Parts 2 and 3 need /dev/shm room for the hold, and memory and swap free beyond it (at least twice the reserve and
# 512 MB, and 1 GB), so that the bound with the hold is not the half-of-free floor and the hold leaves the machine room.
# Every part checks its own needs first; a part this machine cannot run is said so and counted as left out.
#
# Each compile has a time limit (300 s, and 10 s more for each GB its constants need, times UBE_TESTS_FACTOR when
# run-tests.sh runs it with -t); each made program 30 s. The machine swaps for some seconds in each part. On every way
# the script ends (an error, a time limit, Ctrl-C, kill), the compiler and the tools it started are killed and the hold
# in /dev/shm is removed. Only kill -9 of the script itself can leave something behind: the hold, which the next run
# removes, and a compiler or made program that was running, which ends on its own (the compiler within its bound).
#
# Usage: tests/memory-swap.sh <path to ube>
# The compiler needs its std-lib in its own folder or one folder up. Exit code 0 when all three parts passed, 1 when a
# part failed, 2 when none failed but this machine could not run one or more of them ("left out: <reason>"), 3 on wrong
# use. The last line says how many passed, were left out and failed. tests/run-tests.sh runs it after its speed tests.
set -u
compiler="${1:-}"
if [ -z "$compiler" ] || [ ! -f "$compiler" ]; then echo "usage: tests/memory-swap.sh <path to ube>" >&2; exit 3; fi
# The mark the compiler started once more gets: none from outside.
unset UBE_MEMORY_RETRY
factor="${UBE_TESTS_FACTOR:-1}"
root="$(mktemp -d)" || { echo "no temporary folder" >&2; exit 3; }
hold="/dev/shm/ube-memory-swap-$$"
pid=''
step_kb=81920    # one L: 41943041 characters of 2 bytes, in kilobytes (rounded down)
base_kb=262144   # K0 ... K19 (twice K19) and the compiler's own memory, measured on Mint 22.2 (about 256 MB)
margin_kb=262144 # the least room a size must leave on each side of a bound (about three steps)

# Kills a process and every process under it: stopped first, so it starts no more.
kill_tree() {
  local child
  kill -STOP "$1" 2> /dev/null
  for child in $(pgrep -P "$1"); do kill_tree "$child"; done
  kill -KILL "$1" 2> /dev/null
}
# Ends what the script started (the compiler or a made program, with what they started) and removes the hold. Every
# background job of the script is ended too, so one started just before a signal, before pid was set, is not missed.
end_started() {
  local job
  for job in $pid $(jobs -p); do kill_tree "$job"; wait "$job" 2> /dev/null; done
  pid=''
  rm -f "$hold"
}
trap 'end_started; rm -rf "$root"' EXIT
trap 'echo "memory-swap.sh: stopped by a signal"; exit 130' INT TERM HUP
# A hold left by a run that was killed with -9 (its process is gone).
for old in /dev/shm/ube-memory-swap-*; do
  [ -e "$old" ] || continue
  if ! kill -0 "${old##*-}" 2> /dev/null; then rm -f "$old" && echo "removed $old, left by an earlier run"; fi
done

meminfo() { awk -v k="$1:" '$1 == k { print $2 }' /proc/meminfo; }
# The compiler's MemoryRoom: free less the reserve, but never less than half of free (kilobytes).
memory_room() {
  local room=$(( $1 - reserve ))
  [ "$room" -lt $(( $1 / 2 )) ] && room=$(( $1 / 2 ))
  echo "$room"
}
read_memory() {
  available=$(meminfo MemAvailable); swap=$(meminfo SwapFree); total=$(meminfo MemTotal)
  reserve=$((total / 32))
}
mb() { echo $(( $1 / 1024 )); }
# write_program <steps> <file>
write_program() {
  { printf 'Option Explicit\r\nConst K0 = "0123456789ABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789abcdefghijklmnopqrstuvwxyz01234567"\r\n'
    for i in $(seq 1 19); do printf 'Const K%d = K%d & K%d\r\n' "$i" $((i - 1)) $((i - 1)); done
    for i in $(seq 1 "$1"); do printf 'Const L%d = K19 & "%d"\r\n' "$i" $((i % 10)); done
    printf 'Function Main() As Long\r\n  Main = Len(K0)\r\nEnd Function\r\n'; } > "$2"
}
# run_program <part>: runs the made program (at most 30 s) and adds a problem unless it gives 80.
run_program() {
  local ran started
  "$root/program$1" > /dev/null 2>&1 &
  pid=$!
  started=$(date +%s)
  while kill -0 "$pid" 2> /dev/null; do
    if [ $(( $(date +%s) - started )) -ge 30 ]; then
      problems="$problems waited 30 s for the made program to end, and it did not;"
      end_started; return
    fi
    sleep 0.1
  done
  wait "$pid"; ran=$?; pid=''
  [ "$ran" -ne 80 ] && problems="$problems the program gave exit code $ran, not 80;"
}

# compile <part> <steps> <hold kB, or 0> <give-back|keep|none>: compiles a program of that many steps and sets code,
# said, seconds, again (the compiler was started once more) and problems. With a hold, it is written to /dev/shm before
# the start and removed once the compiler has its bound (give-back) or after it ended (keep). Returns 2 when the hold
# could not be written (the part is left out), else 0; problems says what went wrong in the run itself.
compile() {
  local limit bound_ms started bound_seen=''
  code=''; said=''; seconds=0; again=''; problems=''
  write_program "$2" "$root/Program$1.bas"
  rm -f "$root/program$1" "$root/said$1"
  if [ "$3" -gt 0 ]; then
    if ! head -c $(( $3 * 1024 )) /dev/zero > "$hold" 2> "$root/hold-error"; then
      left_reason="the hold of $(mb "$3") MB could not be written to /dev/shm: $(head -1 "$root/hold-error")"
      rm -f "$hold"; return 2
    fi
  fi
  limit=$(awk "BEGIN { printf \"%d\", (300 + 10 * $2 * $step_kb / 1048576) * $factor }")
  # The wait for the bound: 10 s, longer when run-tests.sh gives a factor above 1 (a slow machine).
  bound_ms=$(awk "BEGIN { f = $factor; if (f < 1) f = 1; printf \"%d\", 10000 * f }")
  started=$(date +%s%N)
  "$compiler" "$root/Program$1.bas" "$root/program$1" > "$root/said$1" 2>&1 &
  pid=$!
  while kill -0 "$pid" 2> /dev/null; do
    if [ -z "$bound_seen" ] && grep -q '^Max data size *[0-9]' "/proc/$pid/limits" 2> /dev/null; then
      bound_seen=1
      [ "$4" = give-back ] && rm -f "$hold"
    fi
    if [ "$4" = give-back ] && [ -z "$bound_seen" ] && [ $(( ($(date +%s%N) - started) / 1000000 )) -ge "$bound_ms" ]; then
      problems="$problems waited $((bound_ms / 1000)) s for the compiler to take its bound (a number for Max data size in /proc/$pid/limits), and it did not;"
      end_started; code="none (killed by the script)"; break
    fi
    if [ -z "$again" ] && grep -qa 'UBE_MEMORY_RETRY=' "/proc/$pid/environ" 2> /dev/null; then again=1; fi
    if [ $(( ($(date +%s%N) - started) / 1000000000 )) -ge "$limit" ]; then
      problems="$problems waited $limit s for the compile to end, and it did not;"
      end_started; code="none (killed by the script)"; break
    fi
    sleep 0.1
  done
  if [ -n "$pid" ]; then wait "$pid"; code=$?; pid=''; fi
  if [ "$4" = give-back ] && [ -z "$bound_seen" ] && [ -z "$problems" ]; then
    problems="$problems the compiler ended before it was seen to take its bound (Max data size in /proc/<pid>/limits);"
  fi
  rm -f "$hold"
  seconds=$(( ($(date +%s%N) - started) / 1000000000 ))
  said="$(cat "$root/said$1" 2> /dev/null)"
  return 0
}

passed=0; left=0; failed=0
# result <part> <name> <text>: counts and reports the part from problems.
result() {
  if [ -n "$problems" ]; then failed=$((failed + 1)); echo "FAIL $1. $2 ($3, $seconds s):$problems"
  else passed=$((passed + 1)); echo "  $1. $2 ($3): passed in $seconds s"; fi
}
leave_out() { left=$((left + 1)); echo "  $1. $2: left out: $3"; }

read_memory
echo "MemAvailable $(mb "$available") MB, SwapFree $(mb "$swap") MB, MemTotal $(mb "$total") MB, reserve $(mb "$reserve") MB"
# A limit the user set takes the bound's place and stops the second start: then none of the parts tests the bound.
user_limits=''
[ "$(ulimit -d)" != unlimited ] && user_limits="ulimit -d is $(ulimit -d) KB"
[ "$(ulimit -v)" != unlimited ] && user_limits="$user_limits${user_limits:+, }ulimit -v is $(ulimit -v) KB"

# 1. More than MemAvailable, less than the bound: half way between, at most 1 GB above MemAvailable.
name1='swap counts'
room=$(memory_room $((available + swap)))
gap=$((room - available))
need=$((available + (gap / 2 < 1048576 ? gap / 2 : 1048576)))
steps=$(( (need - base_kb) / step_kb ))
if [ -n "$user_limits" ]; then leave_out 1 "$name1" "$user_limits; the parts test the compiler's own bound"
elif [ "$gap" -lt $((2 * margin_kb)) ]; then
  leave_out 1 "$name1" "the bound would be $(mb "$gap") MB above MemAvailable, less than $(mb $((2 * margin_kb))) MB (SwapFree $(mb "$swap") MB, reserve $(mb "$reserve") MB: the machine needs more free swap)"
elif [ "$steps" -lt 1 ]; then leave_out 1 "$name1" "the size, $(mb "$need") MB, is below the program's own $(mb "$base_kb") MB"
else
  compile 1 "$steps" 0 none
  if [ -z "$problems" ]; then
    [ "$code" != 0 ] && problems="$problems the compiler gave exit code $code;"
    [ -n "$said" ] && problems="$problems the compiler said: $said;"
    [ "$code" = 0 ] && run_program 1
  fi
  result 1 "$name1" "$steps steps, about $(mb $((steps * step_kb + base_kb))) MB, MemAvailable $(mb "$available") MB, bound $(mb "$room") MB"
  sleep 5
fi

# 2 and 3. Between the bound with the hold and the bound without: half the hold from each.
# needs_hold <part> <name>: reads the memory, sets hold_kb and steps, and returns 1 (after leave_out) when the part
# cannot run here.
needs_hold() {
  local free shm with_hold
  read_memory
  hold_kb=2097152
  [ $((reserve + 1048576)) -gt "$hold_kb" ] && hold_kb=$((reserve + 1048576))
  free=$((available + swap))
  with_hold=$((free - hold_kb))
  shm=$(df -k --output=avail /dev/shm 2> /dev/null | tail -1)
  room=$(memory_room "$free")
  need=$((room - hold_kb / 2))
  steps=$(( (need - base_kb) / step_kb ))
  if [ -n "$user_limits" ]; then leave_out "$1" "$2" "$user_limits; the parts test the compiler's own bound"; return 1; fi
  if ! [[ "$shm" =~ ^[0-9]+$ ]] || [ "$shm" -lt $((hold_kb + 65536)) ]; then
    leave_out "$1" "$2" "/dev/shm has ${shm:-no} KB free, not room for the hold of $(mb "$hold_kb") MB"; return 1
  fi
  if [ "$with_hold" -lt $((2 * reserve + 2 * margin_kb)) ] || [ "$with_hold" -lt 1048576 ]; then
    leave_out "$1" "$2" "with the hold of $(mb "$hold_kb") MB the machine would have $(mb "$with_hold") MB free in memory and swap, less than twice the reserve and 512 MB, or 1 GB"
    return 1
  fi
  if [ "$steps" -lt 1 ]; then leave_out "$1" "$2" "the size, $(mb "$need") MB, is below the program's own $(mb "$base_kb") MB"; return 1; fi
  return 0
}

name2='taken again'
if needs_hold 2 "$name2"; then
  if compile 2 "$steps" "$hold_kb" give-back; then
    if [ -z "$problems" ]; then
      [ "$code" != 0 ] && problems="$problems the compiler gave exit code $code;"
      [ -n "$said" ] && problems="$problems the compiler said: $said;"
      [ -z "$again" ] && problems="$problems the compiler was not seen to start once more (no UBE_MEMORY_RETRY in /proc/<pid>/environ);"
      [ "$code" = 0 ] && run_program 2
    fi
    result 2 "$name2" "$steps steps, about $(mb $((steps * step_kb + base_kb))) MB, $(mb "$hold_kb") MB held until the bound was taken, started once more: $([ -n "$again" ] && echo yes || echo no)"
  else leave_out 2 "$name2" "$left_reason"; fi
  sleep 5
fi

name3='nothing more free'
if needs_hold 3 "$name3"; then
  if compile 3 "$steps" "$hold_kb" keep; then
    if [ -z "$problems" ]; then
      [ "$code" != 1 ] && problems="$problems the compiler gave exit code $code, not 1;"
      case "$said" in
        *"error: There is not memory enough to work out the value of L"*": the compiler ran out of memory.") ;;
        *) problems="$problems the compiler said: $said;" ;;
      esac
      [ "$(printf '%s\n' "$said" | wc -l)" -ne 1 ] && problems="$problems it gave more than one line;"
      [ -n "$again" ] && problems="$problems the compiler started once more (UBE_MEMORY_RETRY in /proc/<pid>/environ);"
      [ -e "$root/program3" ] && problems="$problems a program was made;"
    fi
    result 3 "$name3" "$steps steps, about $(mb $((steps * step_kb + base_kb))) MB, $(mb "$hold_kb") MB held throughout, the message once"
  else leave_out 3 "$name3" "$left_reason"; fi
fi

echo "memory-swap: $passed passed, $left left out, $failed failed"
[ "$failed" -gt 0 ] && exit 1
[ "$left" -gt 0 ] && exit 2
exit 0
