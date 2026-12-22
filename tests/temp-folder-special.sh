#!/bin/bash
# Tests that the Linux compiler makes programs whatever characters the temporary folder's path (TMPDIR) holds: the Linux
# form of temp-folder-special.ps1 (0.0.296, second fix round; its head says why: a % in the path made LLVM's tools write
# into a folder that does not exist). For each name below it makes a folder, starts the compiler with TMPDIR set to it,
# and checks that the program is made (exit code 0, no message), that it prints its long constant (through strings.bin
# and the assembler's .incbin) and that nothing is left in the folder. Every compile has a time limit (60 s). (The third
# fix round of 0.0.296 ran each folder a second time through a /bin/sh way for glibc before 2.29; it is gone again, as
# UBE needs glibc 2.34 anyway.)
#
# Usage: tests/temp-folder-special.sh <path to ube>
# The compiler needs its std-lib in its own folder or one folder up. Exit code 0 when all went well.
set -u
compiler="${1:?usage: tests/temp-folder-special.sh <path to ube>}"
root="$(mktemp -d)"
text='0123456789012345678901234567890123456789012345678901234567890123456789012345678901234567890123456789'
printf 'Option Explicit\r\nConst LONG_TEXT = "%s"\r\nSub Main()\r\n  Console.Show\r\n  Console.WriteText LONG_TEXT & vbLf\r\nEnd Sub\r\n' "$text" > "$root/Program.bas"
names=('pct%x' '%TMPDIR%' 'a%20b%' "sp ace ! ^ & ' ( ) ; , = # [ ] { } ~ \$x \`q\` \"d\" \\ * ? æøå" 'xあ中%')
failed=0
runs=0
for name in "${names[@]}"; do
  runs=$((runs + 1))
  temp="$root/$name"
  mkdir -p "$temp"
  rm -f "$root/program"
  said="$(TMPDIR="$temp" timeout 60 "$compiler" "$root/Program.bas" "$root/program" 2>&1)"
  code=$?
  problems=''
  [ "$code" -ne 0 ] && problems="$problems the compiler gave exit code $code;"
  [ -n "$said" ] && problems="$problems the compiler said: $said;"
  if [ "$code" -eq 0 ]; then
    if [ ! -x "$root/program" ]; then
      problems="$problems no program was made;"
    else
      printed="$(timeout 30 "$root/program")"
      ran=$?
      [ "$ran" -ne 0 ] || [ "$printed" != "$text" ] && problems="$problems the program gave exit code $ran and printed '$printed';"
    fi
  fi
  left="$(ls -A "$temp")"
  [ -n "$left" ] && problems="$problems left in the temporary folder: $left;"
  if [ -n "$problems" ]; then
    failed=$((failed + 1))
    echo "FAIL (TMPDIR ending in '$name'):$problems"
  else
    echo "  TMPDIR ending in '$name': passed"
  fi
done
rm -rf "$root"
echo "$((runs - failed)) of $runs runs passed"
[ "$failed" -eq 0 ]
