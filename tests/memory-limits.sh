#!/bin/bash
# The memory-limit sweep on Linux (0.0.298; its Windows half is run-tests.ps1's MemoryLimits): Hello world is compiled
# under each address-space limit (ulimit -v, MB: the compiler and the LLVM tools it starts) in the list, one after the
# other. Each compile must end with success (exit code 0, the program made, no message), with the memory message
# alone (exit code 2, one line "Error: There is not memory enough ..."), or, where the system cannot load an LLVM tool
# under the limit, with the loader's words alone (exit code 2, one line 'Error: "...clang" could not be started: ...
# error while loading shared libraries: ...'; fix round 5 of 0.0.298: the compiler no longer guesses that this is a
# lack of memory). Anything else fails: no end within the time limit (a hang), a crash, an internal error, "File too
# large", a false error in the source, a word on standard output, or a process the compile started (clang, ld.lld)
# still running after it (its process group, as the Windows half checks its job). 0.0.297 said "The temporary
# file ... program.ll cannot be written: File too large (27)" at -v 105 to 108 MB (exit code 2, a false reason),
# an internal error when clang's libraries could not be mapped (110 to 215 MB) and ld.lld's std::system_error (270 to
# 490 MB). The list starts with room above the compiler's own low-memory zone (0.0.298
# still hangs or gives false errors in places up to -v 65 MB on Mint, until Option Errors, 0.0.300), so that its memory
# can grow some; this sweep is meant to be widened then: give a longer list as the second argument, or change LIMITS.
#
# Each compile may take 30 s, times UBE_TESTS_FACTOR when run-tests.sh runs it with -t; on its time limit the compiler
# and everything it started are killed (timeout signals its process group).
#
# Usage: tests/memory-limits.sh <path to ube> [list of MB, separated by spaces]
# The compiler needs its std-lib in its own folder or one folder up. One line per limit (PASS or FAIL and why); the last
# line says how many passed. Exit code 0 when every limit passed, 1 when one failed, 3 on wrong use. tests/run-tests.sh
# runs it after its speed tests, as one more case.
set -u
LIMITS="80 90 100 105 106 107 108 110 120 160 220 300 400"
compiler="${1:-}"
limits="${2:-$LIMITS}"
if [ -z "$compiler" ] || [ ! -f "$compiler" ]; then echo "usage: tests/memory-limits.sh <path to ube> [list of MB]" >&2; exit 3; fi
factor="${UBE_TESTS_FACTOR:-1}"
seconds=$(awk "BEGIN { printf \"%d\", 30 * $factor }")
work="$(mktemp -d)" || { echo "no temporary folder" >&2; exit 3; }
trap 'rm -rf "$work"' EXIT
printf 'Sub Main()\r\n  Console.WriteLine "Hello" & CStr(42)\r\nEnd Sub\r\n' > "$work/Hello.bas"
passed=0
failed=0
for mb in $limits; do
  rm -f "$work/hello" "$work/out" "$work/err"
  started=$(date +%s%N)
  # In the background, so that its process id is known: the subshell becomes timeout (exec), which runs the compiler in a
  # process group of its own whose id is that process id (timeout makes one when it is not in the foreground of a
  # terminal). Everything the compiler starts is in that group too.
  ( ulimit -v $(( mb * 1024 )) || exit 125; exec timeout -s KILL "$seconds" "$compiler" "$work/Hello.bas" "$work/hello" ) > "$work/out" 2> "$work/err" &
  group=$!
  wait "$group"
  code=$?
  # Nothing the compile started may be left running after it (an LLVM tool the compiler did not end and wait for): the
  # group must be empty within 2 s (a process just killed may still be on its way out).
  left=$(pgrep -g "$group" -l 2>/dev/null | tr "\n" " ")
  tries=0
  while [ -n "$left" ] && [ $tries -lt 20 ]; do
    sleep 0.1
    tries=$(( tries + 1 ))
    left=$(pgrep -g "$group" -l 2>/dev/null | tr "\n" " ")
  done
  if [ -n "$left" ]; then kill -KILL -- "-$group" 2>/dev/null; fi
  ms=$(( ($(date +%s%N) - started) / 1000000 ))
  err=$(tr -d '\r' < "$work/err")
  lines=$(printf '%s\n' "$err" | grep -c .)
  why=''
  if [ "$code" -eq 125 ]; then
    why='ulimit -v could not be set'
  elif [ "$code" -eq 137 ]; then
    why="no end within $seconds s (a hang)"
  elif [ "$code" -eq 0 ]; then
    [ -f "$work/hello" ] || why='exit code 0, but no program was made'
    [ -n "$err" ] && why="exit code 0 with a message: $err"
  elif ! { [ "$code" -eq 2 ] && [ "$lines" -eq 1 ] && [[ "$err" != *"File too large"* ]] && \
           { [[ "$err" == "Error: There is not memory enough "* ]] || \
             { [[ "$err" == 'Error: "'*'" could not be started: '* ]] && [[ "$err" == *'error while loading shared libraries: '* ]]; }; }; }; then
    why="exit code $code, neither success nor the memory message or the loader's words alone: $(printf '%s' "$err" | tr '\n' ' ' | cut -c1-300)"
  fi
  [ -s "$work/out" ] && why="${why:+$why; }the compiler wrote to standard output: $(tr '\n' ' ' < "$work/out" | cut -c1-200)"
  [ -n "$left" ] && why="${why:+$why; }processes left running after the compile: $left"
  if [ -z "$why" ]; then
    passed=$(( passed + 1 ))
    echo "PASS -v $mb MB: exit code $code, $ms ms"
  else
    failed=$(( failed + 1 ))
    echo "FAIL -v $mb MB: $why ($ms ms)"
  fi
done
echo "$passed of $(( passed + failed )) limits passed"
[ "$failed" -eq 0 ] || exit 1
exit 0
