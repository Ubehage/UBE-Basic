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
# 490 MB). Since 0.0.300 (VB6's error propagation; 0.0.299 hung or gave false errors in places up to -v 65 MB on Mint)
# the list is every MB from 1 to 60, then every 10 MB up to 300 (success from 270 MB on Mint, measured 2026-12-23).
# Each compile gets a TMPDIR of its own, which must be empty after it (the compile's temporary folder removed).
# At the lowest limits the compiler cannot be started at all, and what the system says is accepted, alone, and said
# in a line of its own ("not started"). Measured on Mint (kernel 7.0, 0.0.302, 2026-12-24) with strace -f outside the
# limit, 8 runs at every MB from 1 to 15, the same every run: at 1 and 2 MB timeout's libc cannot be mapped (the
# loader's words, "timeout: error while loading shared libraries: libc.so.6: failed to map segment from shared
# object", exit code 127; the compiler is never started); at 3 MB the compiler's execve fails with ENOMEM after the
# old program (timeout's child) is gone, the kernel ends that child with SIGSEGV (si_code SI_KERNEL), and timeout
# ends itself with the same signal (exit code 139, nothing written); at 4 and 5 MB the compiler's execve succeeds but
# its libc cannot be mapped (the loader's words with the compiler's path, exit code 127; no UBE code runs); from
# 6 MB on the compiler runs and says it has not memory enough. So the loader's words are accepted at NOSTART MB and
# less, and exit code 139 with nothing written only at the limits in NOSTART_SEGV. Bash's own report of that
# signal ("Segmentation fault") is kept out of the output.
#
# Each compile may take 30 s, times UBE_TESTS_FACTOR when run-tests.sh runs it with -t; on its time limit the compiler
# and everything it started are killed (timeout signals its process group).
#
# Usage: tests/memory-limits.sh <path to ube> [list of MB, separated by spaces]
# The compiler needs its std-lib in its own folder or one folder up. One line per limit (PASS or FAIL and why); the last
# line says how many passed. Exit code 0 when every limit passed, 1 when one failed, 3 on wrong use. tests/run-tests.sh
# runs it after its speed tests, as one more case.
set -u
LIMITS="$(seq 1 60 | tr "\n" " ")$(seq 70 10 300 | tr "\n" " ")"
NOSTART=5
NOSTART_SEGV=' 3 '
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
  rm -rf "$work/hello" "$work/out" "$work/err" "$work/tmp"
  mkdir "$work/tmp"
  started=$(date +%s%N)
  # In the background, so that its process id is known: the subshell becomes timeout (exec), which runs the compiler in a
  # process group of its own whose id is that process id (timeout makes one when it is not in the foreground of a
  # terminal). Everything the compiler starts is in that group too.
  ( export TMPDIR="$work/tmp"; ulimit -v $(( mb * 1024 )) || exit 125; exec timeout -s KILL "$seconds" "$compiler" "$work/Hello.bas" "$work/hello" ) > "$work/out" 2> "$work/err" &
  group=$!
  # Bash reports a job ended by a signal on its standard error while it waits ("line N: PID Segmentation fault ..."):
  # kept out, since the line below says what happened.
  wait "$group" 2>/dev/null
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
  nostart=''
  if [ "$code" -eq 125 ]; then
    why='ulimit -v could not be set'
  elif [ "$code" -eq 137 ]; then
    why="no end within $seconds s (a hang)"
  elif [ "$code" -eq 0 ]; then
    [ -f "$work/hello" ] || why='exit code 0, but no program was made'
    [ -n "$err" ] && why="exit code 0 with a message: $err"
  elif [ "$mb" -le "$NOSTART" ] && [ "$code" -eq 127 ] && [ "$lines" -eq 1 ] && \
       [[ "$err" == *': error while loading shared libraries: '* ]]; then
    # Not started: the loader's words (NOSTART).
    if [[ "$err" == 'timeout: '* ]]; then
      nostart="the system cannot load timeout under $mb MB: its libc cannot be mapped, exit code 127"
    else
      nostart="the system cannot load the compiler under $mb MB: its libc cannot be mapped, exit code 127"
    fi
  elif [[ "$NOSTART_SEGV" == *" $mb "* ]] && [ "$code" -eq 139 ] && [ -z "$err" ]; then
    # Not started: the compiler's execve failed and the kernel ended the process with SIGSEGV (NOSTART_SEGV).
    nostart="the system cannot load the compiler under $mb MB: SIGSEGV from execve, exit code 139"
  elif ! { [ "$code" -eq 2 ] && [ "$lines" -eq 1 ] && [[ "$err" != *"File too large"* ]] && \
           { [[ "$err" == "Error: There is not memory enough "* ]] || \
             { [[ "$err" == 'Error: "'*'" could not be started: '* ]] && [[ "$err" == *'error while loading shared libraries: '* ]]; }; }; }; then
    why="exit code $code, neither success nor the memory message or the loader's words alone: $(printf '%s' "$err" | tr '\n' ' ' | cut -c1-300)"
  fi
  [ -s "$work/out" ] && why="${why:+$why; }the compiler wrote to standard output: $(tr '\n' ' ' < "$work/out" | cut -c1-200)"
  [ -n "$left" ] && why="${why:+$why; }processes left running after the compile: $left"
  leftover=$(ls -A "$work/tmp" | tr '\n' ' ')
  [ -n "$leftover" ] && why="${why:+$why; }the compiler left in its TMPDIR: $leftover"
  if [ -z "$why" ] && [ -n "$nostart" ]; then
    passed=$(( passed + 1 ))
    echo "PASS -v $mb MB: not started ($nostart), $ms ms"
  elif [ -z "$why" ]; then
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
