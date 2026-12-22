#!/bin/bash
# Tests that the Linux compiler can make a program again while the one it made before still runs (0.0.296, fourth fix
# round): Linux lets no one open a running program for writing ("Text file busy"), and the compiler's check of the
# output at the start did that, so compiling again failed until the program ended. The new program is renamed onto the
# old one, which Linux allows. A program that sleeps 30 s is made and started; then the same source is compiled to the
# same file again: the compiler must succeed with no message, the old program must still run, the file must be a new
# program that can be run, and the compiler's temporary folder must be gone. The Windows form is in
# temp-file-shared.ps1 (there the compiler must refuse at once and say that the program is still running, as Windows
# refuses to replace it). About 10 s; every compile has a time limit (60 s).
# It runs twice (fifth fix round of 0.0.296):
#   - TMPDIR on the same filesystem as the output: the new program is renamed onto the old one;
#   - TMPDIR on another filesystem than the output (TMPDIR under /dev/shm, a tmpfs, and the output under $HOME; checked
#     with stat -f): rename gives EXDEV, so the compiler unlinks the old file and writes the new program as a new file.
#
# Usage: tests/output-running.sh <path to ube>
# The compiler needs its std-lib in its own folder or one folder up. Exit code 0 when all went well.
set -u
compiler="${1:?usage: tests/output-running.sh <path to ube>}"
failed=0

# Runs the test with the output in the folder $2 and TMPDIR the folder $3; $1 names the run. Says what went wrong.
run_test() {
  local name="$1" out="$2" tmp="$3" problems='' said code running before
  printf 'Option Explicit\r\nPrivate Declare Function Pause Lib "libc.so.6" Alias "sleep" (ByVal Seconds As Long) As Long\r\nSub Main()\r\n  Call Pause(30)\r\nEnd Sub\r\n' > "$out/Sleeper.bas"
  said="$(TMPDIR="$tmp" timeout 60 "$compiler" "$out/Sleeper.bas" "$out/sleeper" 2>&1)" || problems="$problems the first compile failed: $said;"
  if [ -z "$problems" ]; then
    "$out/sleeper" & running=$!
    sleep 0.5
    before="$(stat -c %i "$out/sleeper")"
    said="$(TMPDIR="$tmp" timeout 60 "$compiler" "$out/Sleeper.bas" "$out/sleeper" 2>&1)"
    code=$?
    [ "$code" -ne 0 ] && problems="$problems compiling again while the program ran gave exit code $code;"
    [ -n "$said" ] && problems="$problems the compiler said: $said;"
    kill -0 "$running" 2> /dev/null || problems="$problems the running program had ended (nothing was tested, or it was stopped);"
    [ "$(stat -c %i "$out/sleeper")" = "$before" ] && problems="$problems the file is still the old program;"
    [ -x "$out/sleeper" ] || problems="$problems the new program is not there or cannot be run;"
    # The new program runs: stopped by timeout after 1 s (exit 124), it was running its Pause.
    timeout 1 "$out/sleeper"; code=$?
    [ "$code" -ne 124 ] && problems="$problems the new program gave exit code $code instead of running until stopped;"
    [ -n "$(ls -A "$tmp")" ] && problems="$problems the compiler left in TMPDIR: $(ls -A "$tmp");"
    kill "$running" 2> /dev/null
    wait "$running" 2> /dev/null
  fi
  if [ -n "$problems" ]; then
    echo "FAIL (compiling again while the program runs, $name):$problems"
    failed=1
  else
    echo "Compiling again while the program runs, $name: passed"
  fi
}

# TMPDIR on the same filesystem as the output.
root="$(mktemp -d)"
mkdir "$root/out" "$root/tmp"
if [ "$(stat -c %d "$root/out")" != "$(stat -c %d "$root/tmp")" ]; then
  echo "FAIL (TMPDIR on the same filesystem): $root/out and $root/tmp are on different filesystems (nothing was tested)"
  failed=1
else
  run_test 'TMPDIR on the same filesystem' "$root/out" "$root/tmp"
fi
rm -rf "$root"

# TMPDIR on another filesystem: under /dev/shm (tmpfs), the output under $HOME.
out="$(mktemp -d -p "$HOME" ube-output-running-XXXXXX)"
tmp="$(mktemp -d -p /dev/shm ube-output-running-XXXXXX)"
if [ -z "$out" ] || [ -z "$tmp" ]; then
  echo "FAIL (TMPDIR on another filesystem): no folder could be made under \$HOME or /dev/shm (nothing was tested)"
  failed=1
elif [ "$(stat -f -c %i "$out")" = "$(stat -f -c %i "$tmp")" ] || [ "$(stat -c %d "$out")" = "$(stat -c %d "$tmp")" ]; then
  echo "FAIL (TMPDIR on another filesystem): $out ($(stat -f -c %T "$out")) and $tmp ($(stat -f -c %T "$tmp")) are on the same filesystem (nothing was tested)"
  failed=1
else
  echo "  output on $(stat -f -c %T "$out"), TMPDIR on $(stat -f -c %T "$tmp")"
  run_test 'TMPDIR on another filesystem' "$out" "$tmp"
fi
[ -n "$out" ] && rm -rf "$out"
[ -n "$tmp" ] && rm -rf "$tmp"
exit $failed
