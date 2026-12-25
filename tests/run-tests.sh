#!/bin/bash
# Runs UBE's test cases on Linux and reports every failure and the total: the Linux version of run-tests.ps1,
# for a compiler built for Linux (bootstrap/UBELinux.ube). It reads the same case.txt keys (run-tests.ps1's
# head says what each means).
#
# Usage: tests/run-tests.sh -c <path to ube> [-o <name, may use * and ?>] [-j <jobs>] [-l <locale>] [-t <factor>] [-s <seed>]
# -j: how many cases run at once (default: the processors). -l: the locale the made programs run with (LANG and
# LC_ALL; default da_DK.UTF-8, as the expected outputs were made with Danish regional settings; a locale the system
# lacks is made in the work folder with localedef, no install needed). -t: a case's
# own time-limit is multiplied by this (default 1), for a machine slower than the owner's PC (a VM). The cases with a
# time-limit of their own (speed tests) run one at a time after the others, as in run-tests.ps1. -s: the never-crash
# test's seed (default 1, as run-tests.ps1's -NeverCrashSeed; below 0 leaves it out, and so does -o): after the other
# cases it gives the compiler the same damaged inputs as run-tests.ps1 with that seed, -j at once, and counts as one
# more case (make_damaged_inputs, crash_input). After the speed tests and alone, tests/memory-limits.sh compiles Hello
# world under a list of ulimit -v limits, each to end in success or the memory message (the memory-limit sweep; one more
# case, named memory-limits for -o; its Windows half is run-tests.ps1's). Last, alone, tests/memory-swap.sh tests the
# compiler's memory bound with sizes taken from the machine's free memory and swap, and counts as one more case: passed,
# left out when the machine cannot run a part of it (its reasons are printed), or failed (-o leaves it out too).
# A case's own library (library = <folder>) made for Windows alone (a win-lib and no lin-lib) gets the
# repository's lin-lib; one that tests the platform part has a lin-lib of its own.
#
# Linux's differences (LANGUAGE.md "Linux") are counted apart from failures: an exit code is 8 bits there, and a
# line ends in LF, so an output or file that differs from the expected only in CR LF counts as such. A case can
# say what Linux gives where it differs otherwise: linux-<key> takes the place of <key> (linux-source,
# linux-program-exit, linux-program-output, linux-program-memory-limit, ...; linux-message of all messages, "linux-message = none" for none;
# "linux-compiler-memory-limit = none" for no limit on Linux, where the system's own memory is what the case tests), or
# "linux = skip <reason>" leaves it out on Linux. run-tests.ps1 does not read these keys.
# Linux's forms of the Windows-only keys: program-subsystem is not checked (a Linux program has no subsystem;
# Option Console and Console=Yes do nothing there); command-line is not read (Linux passes a program its arguments
# one by one: there is no command line to split, and such a case gives linux-arguments); program-imports needs
# linux-program-imports, the made program's imports as "<needed libraries>: <names, sorted>" (readelf); program-imports-known
# needs linux-program-imports-known = <list under tests/cases> <library> <highest version> (as
# "import-floor-exists/glibc-2.39-libc.txt libc.so.6 2.34"): the program needs no library but that one, and each name it
# takes has a default version in the list no newer than the highest; lock-source and
# lock-library make the file unreadable
# (chmod a-r) while the compiler runs, as Linux has no enforced locks (left out when the tests run as root, who reads
# any file); llvm = none and no-program give the compiler a PATH with no LLVM, or with stand-ins for clang and ld.lld
# that report success and make nothing (the Linux compiler finds LLVM through PATH); not-a-program, dll-missing and dll-fails
# give it stand-ins the system cannot start (files that are no program, programs that need a library that is nowhere
# or is no library); commit-limit stand-ins that need a library of 1 GB of zeroed data, which the loader cannot map under
# the compiler-memory-limit; Linux's own kinds, for
# linux-llvm: not-runnable puts a folder whose clang and ld.lld may not be run before the PATH, empty-path gives an
# empty PATH and runs the compiler in a folder that holds stand-ins (a shell then searches the current folder only),
# unset-path gives it no PATH at all; empty-path-none an empty PATH in a folder without LLVM; unset-path-none no PATH, the
# folders a shell then searches hidden by empty ones (a mount namespace of its own, unshare -r -m: no root needed);
# work-folder-gone a clang that removes the compile's temporary folder it runs in, so the next tool cannot be started there.
# Linux's own key linux-tool-stack-limit = <KB> starts the compiler with that soft stack limit (ulimit -S -s) and checks
# that clang and ld.lld get it too (stand-ins first in its PATH note the limit they got, then start the real tools).
# Linux's own keys for the made program: linux-program-stack-limit = <KB> runs it with that stack limit, soft and hard
# (ulimit -s), and linux-program-environment = <KB> with about that much more environment (variables UBE_FILL_<n>).
# program-console runs the program on a terminal of its own (a pseudo-terminal made by util-linux's script, which the
# system must have, else the case is left out): its program-input is typed when the program waits for it, and its
# output is what the terminal got, colour sequences included (program-console-colors needs nothing more); the cases
# give Linux's form in linux-program-input and linux-program-output. linux-program-console-typed = <file> runs it once
# more with the same input typed one part at a time, each after the program waits for it (run_on_terminal), and
# compares that terminal's stream with the file.
# program-arguments: as in run-tests.ps1, the made program's arguments, in every way it runs; {repository} and {case} in
# them become the paths of the repository (the folder above tests) and of the case's folder, each one argument (quoted
# for the shell), for a program that reads the repository's source (import-floor-exists).
# A failed case's work folder is kept in ${TMPDIR:-/tmp}/ube-test-failures/<case> (the made program, its output and
# standard error, the compiler's), and an output that differs names its first differing line.
# Exit code: 0 when no case failed.
set -u
compiler=''
only=''
jobs=$(nproc)
locale_name='da_DK.UTF-8'
factor=1
seed=1
while getopts 'c:o:j:l:t:s:' option; do
  case "$option" in
    s) seed="$OPTARG" ;;
    t) factor="$OPTARG" ;;
    c) compiler="$OPTARG" ;;
    o) only="$OPTARG" ;;
    j) jobs="$OPTARG" ;;
    l) locale_name="$OPTARG" ;;
    *) echo "usage: $0 -c <ube> [-o <pattern>] [-j <jobs>] [-l <locale>] [-t <factor>] [-s <seed>]" >&2; exit 2 ;;
  esac
done
if ! [[ "$seed" =~ ^-?[0-9]{1,10}$ ]] || [ "$seed" -lt -2147483648 ] || [ "$seed" -gt 2147483647 ]; then
  echo "the seed must be a whole number of 32 bits (as run-tests.ps1's [int]): -s $seed" >&2; exit 2
fi
if [ -z "$compiler" ] || [ ! -f "$compiler" ]; then echo "no compiler: give -c <path to ube>" >&2; exit 2; fi
here="$(cd "$(dirname "$0")" && pwd)"
root="$(dirname "$here")"
cases="$here/cases"
compiler="$(cd "$(dirname "$compiler")" && pwd)/$(basename "$compiler")"
work="$(mktemp -d "${TMPDIR:-/tmp}/ube-tests-XXXXXXXX")"
# The shared compiler: a copy with the repository's library one folder up, as in the repository.
mkdir -p "$work/shared/ube"
cp "$compiler" "$work/shared/ube/ube"
cp -r "$root/std-lib" "$work/shared/std-lib"
export UBE_TESTS_WORK="$work" UBE_TESTS_CASES="$cases" UBE_TESTS_ROOT="$root" UBE_TESTS_LOCALE="$locale_name" UBE_TESTS_FACTOR="$factor"
# The locales the programs need: the run's, and those of the Windows locale IDs the cases compare text by (StrComp with
# a compare value of 3, 7, &H406, &H407, &H409, &H40F, 1033 or &H46D sorts by that ID's locale, LocaleNames.bas). When one is missing (locale
# writes a warning for it), all of them are made in the work folder from glibc's own definitions (localedef: no
# install, no sudo), and the programs find them there through LOCPATH, which hides the system's own.
locales_needed="$locale_name en_US.UTF-8 de_DE.UTF-8 ca_ES.UTF-8 da_DK.UTF-8 is_IS.UTF-8 tk_TM.UTF-8"
locale_missing=''
for locale_one in $locales_needed; do
  [ -n "$(LC_ALL="$locale_one" locale 2>&1 >/dev/null)" ] && locale_missing=1
done
if [ -n "$locale_missing" ]; then
  mkdir -p "$work/locale"
  for locale_one in $locales_needed; do
    locale_charset="${locale_one#*.}"
    [ "$locale_charset" = "$locale_one" ] && locale_charset='UTF-8'
    if ! localedef -i "${locale_one%%.*}" -f "$locale_charset" "$work/locale/$locale_one" >/dev/null 2>&1; then
      echo "the locale $locale_one is not on this system and localedef cannot make it" >&2
      exit 2
    fi
  done
  export LOCPATH="$work/locale"
fi

# Runs a program on a terminal of its own (program-console): the command line $1 (the program $6 and its arguments),
# its input $2 typed into the terminal, the terminal's stream into $3; writes the program's exit code to $4 and how
# long it ran (ms) to $4.ms. With $5 = typed the input is typed
# one part at a time (a part ends after an Enter, CR, or a Ctrl+D), each once the program has read the parts before
# it and waits for more (asleep in the terminal's read again, or in poll for 100 ms, its count of reads grown), as a
# user types after each prompt; a part left when the program ends is not typed. Otherwise all of it is typed once the program first waits,
# so what it reads later was typed ahead. Each wait ends after 5 s, or when script has ended (its program ended). The
# input reaches script through a fifo that stays open until script ends, so script never sees its input end early.
# The program is found among script's processes by the file it runs (/proc/<pid>/exe; since 0.0.293, before by its
# command line, which missed on '' or a regex character). A part typed without seeing the program wait (it was not
# found, or did not wait within 5 s) is written to $4.fallback, and the case fails with it.
run_on_terminal() {
  local command_line="$1" input="$2" out="$3" exit_file="$4" typed="$5" program="$6" parts=() part
  if [ "$typed" = typed ]; then
    rm -f "$out".part.*
    perl -e 'local $/; open my $f, "<:raw", $ARGV[0] or exit 1; my $t = <$f>; my $n = 0;
      while ($t =~ /\G([^\r\x04]*[\r\x04]|[^\r\x04]+)/gc) { open my $o, ">:raw", sprintf("%s.part.%03d", $ARGV[1], $n++); print $o $1; close $o }' \
      "$input" "$out"
    for part in "$out".part.*; do [ -e "$part" ] && parts+=("$part"); done
  else
    parts=("$input")
  fi
  [ "$input" = /dev/null ] && parts=()
  program="$(readlink -f -- "$program")"
  local fifo="$out.fifo" script_pid feed waited pid='' reads=-1 now started number=0 polls wchan
  rm -f "$fifo" "$exit_file.fallback"; mkfifo "$fifo"
  started=$(date +%s%N)
  timeout -s KILL 10 script -q -e -E always -c "$command_line" /dev/null < "$fifo" > "$out" 2>/dev/null &
  script_pid=$!
  exec {feed}> "$fifo"
  for part in "${parts[@]+"${parts[@]}"}"; do
    waited=0; polls=0; number=$((number + 1))
    while [ "$waited" -lt 100 ] && kill -0 "$script_pid" 2>/dev/null; do
      [ -z "$pid" ] && pid="$(find_program "$script_pid" "$program")"
      if [ -n "$pid" ]; then
        now="$(sed -n 's/^syscr: //p' "/proc/$pid/io" 2>/dev/null)"
        wchan="$(cat "/proc/$pid/wchan" 2>/dev/null)"
        if [ -n "$now" ] && [ "$now" -gt "$reads" ]; then
          case "$wchan" in
            *wait_woken*|*n_tty_read*) break ;;
            # Asleep in poll (ReadKey and InKey wait so since 0.0.293, for a key or a terminal signal): waiting for a
            # key once seen there three times in a row (100 ms), longer than the 50 ms ReadKey waits for the rest of
            # an escape sequence.
            *poll*) polls=$((polls + 1)); [ "$polls" -ge 3 ] && break ;;
            *) polls=0 ;;
          esac
        fi
      fi
      sleep 0.05; waited=$((waited + 1))
    done
    kill -0 "$script_pid" 2>/dev/null || break
    if [ -z "$pid" ]; then
      echo "part $number of the input typed after 5 s: the program was not found among script's processes" >> "$exit_file.fallback"
    elif [ "$waited" -ge 100 ]; then
      echo "part $number of the input typed after 5 s: the program did not wait for it" >> "$exit_file.fallback"
    fi
    [ -n "$pid" ] && reads="$(sed -n 's/^syscr: //p' "/proc/$pid/io" 2>/dev/null)"
    [ -z "$reads" ] && reads=-1
    ( cat "$part" >&"$feed" ) 2>/dev/null
  done
  wait "$script_pid"
  echo "$?" > "$exit_file"
  echo $(( ($(date +%s%N) - started) / 1000000 )) > "$exit_file.ms"
  exec {feed}>&-
  rm -f "$fifo"
}

# Prints the process id of the process below $1 (its children, theirs, ... four levels) that runs the file $2.
find_program() {
  local level parents="$1" children p
  for level in 1 2 3 4; do
    children=''
    for p in $parents; do children="$children $(pgrep -P "$p" | tr '\n' ' ')"; done
    for p in $children; do
      if [ "$(readlink "/proc/$p/exe" 2>/dev/null)" = "$2" ]; then echo "$p"; return; fi
    done
    parents="$children"
  done
}

# Returns " at line <n>: '<line>' where '<line>' was expected" for the first line where the file $1 differs from the
# file $2 (a CR before a line end of $2 left out), each cut to 200 characters, or "" when no line differs. $2 is
# known by its name, not as the first file read, so that an empty one is still the expected file.
first_difference() {
  awk 'FILENAME == ARGV[1] { sub(/\r$/, ""); want[FNR] = $0; wanted = FNR; next }
    { seen = FNR; if (!(FNR in want) || want[FNR] != $0) { found = 1; printf " at line %d: %c%s%c where %c%s%c was expected", FNR, 39, substr($0, 1, 200), 39, 39, ((FNR in want) ? substr(want[FNR], 1, 200) : "(no more lines)"), 39; exit } }
    END { if (!found && (seen < wanted)) printf " at line %d: no more lines where %c%s%c was expected", seen + 1, 39, substr(want[seen + 1], 1, 200), 39 }' "$2" "$1"
}

run_case() {
  local name="$1"
  local folder="$UBE_TESTS_CASES/$name"
  local dir="$UBE_TESTS_WORK/run/$name"
  local result="$UBE_TESTS_WORK/results/$name"
  mkdir -p "$dir"
  declare -A cfg=()
  local messages=() files=() linux_messages=()
  local line key value
  while IFS= read -r line || [ -n "$line" ]; do
    line="${line%$'\r'}"
    line="$(echo "$line" | sed -e 's/^[[:space:]]*//' -e 's/[[:space:]]*$//')"
    [ -z "$line" ] && continue
    [ "${line:0:1}" = '#' ] && continue
    key="$(echo "${line%%=*}" | sed 's/[[:space:]]*$//')"
    value="$(echo "${line#*=}" | sed 's/^[[:space:]]*//')"
    case "$key" in
      message) messages+=("$value") ;;
      linux-message) cfg[linux-message]=1; linux_messages+=("$value") ;;
      program-file) files+=("$value") ;;
      *) cfg[$key]="$value" ;;
    esac
  done < "$folder/case.txt"
  get() { if [ -n "${cfg[$1]+x}" ]; then echo "${cfg[$1]}"; else echo "$2"; fi; }
  # Left out on Linux.
  local skip=''
  if [ "$(get linux '')" != '' ]; then skip="$(get linux '')"; fi
  [ "$(get program-console no)" = yes ] && ! command -v script > /dev/null && skip='program-console (the system has no script to make a terminal)'
  if [ "$(id -u)" = 0 ] && { [ "$(get lock-source no)" = yes ] || [ -n "$(get lock-library '')" ]; }; then
    skip='lock-source or lock-library (root reads any file, so none can be made unreadable)'
  fi
  if [ -n "$skip" ]; then echo "SKIP $name: $skip" > "$result"; return; fi
  # linux-<key> takes the place of <key> (linux-message of every message).
  for key in "${!cfg[@]}"; do
    case "$key" in
      linux-message|linux) ;;
      linux-*) cfg[${key#linux-}]="${cfg[$key]}" ;;
    esac
  done
  # "linux-compiler-memory-limit = none": no limit on Linux, where the case has one for Windows.
  if [ "${cfg[compiler-memory-limit]:-}" = none ]; then unset 'cfg[compiler-memory-limit]'; fi
  if [ "${cfg[linux-message]+x}" = x ]; then messages=("${linux_messages[@]}"); fi
  if [ "${#messages[@]}" -eq 1 ] && [ "${messages[0]}" = none ] && [ "${cfg[linux-message]+x}" = x ]; then messages=(); fi
  # The cases' paths are written as on Windows: \ is / here.
  for key in source source-name source-prefix source-head program-output program-error program-input library lock-library; do
    if [ -n "${cfg[$key]+x}" ]; then cfg[$key]="${cfg[$key]//\\//}"; fi
  done
  local index
  for index in "${!files[@]}"; do files[$index]="${files[$index]//\\//}"; done

  local reasons=() notes=()
  # The source.
  local kind source_name source
  kind="$(get source Program.bas)"
  source_name="$(get source-name '')"
  case "$kind" in
    empty) [ -z "$source_name" ] && source_name='empty.bas'; source="$dir/$source_name"; : > "$source" ;;
    missing) source="$dir/missing.bas" ;;
    none) source='' ;;
    folder) source="$dir/folder"; mkdir -p "$source" ;;
    long-name) source="$dir/$(printf 'a%.0s' $(seq 1 300)).bas" ;;
    *)
      [ -z "$source_name" ] && source_name="$kind"
      source="$dir/$source_name"
      mkdir -p "$(dirname "$source")"
      cp "$folder/$kind" "$source"
      case "${kind,,}" in
        *.ube|*.vbp)
          (cd "$folder" && find . -type f ! -name case.txt ! -path "./$kind" -print0) |
            while IFS= read -r -d '' file; do mkdir -p "$dir/$(dirname "$file")"; cp "$folder/$file" "$dir/$file"; done ;;
      esac ;;
  esac
  if [ -n "${cfg[source-prefix]+x}" ]; then
    local repeat
    repeat="$(get source-prefix-repeat 1)"
    {
      [ -n "${cfg[source-head]+x}" ] && cat "$folder/${cfg[source-head]}"
      if [ "$(get source-prefix-numbered no)" = yes ]; then
        # One perl for all the copies, each with {n} its number (a sed for each was too slow for 800000 copies).
        perl -e 'open(my $f, "<:raw", $ARGV[0]) or die; local $/; my $t = <$f>; binmode STDOUT; for my $i (1 .. $ARGV[1]) { (my $c = $t) =~ s/\{n\}/$i/g; print $c }' "$folder/${cfg[source-prefix]}" "$repeat"
      else
        perl -e 'open(my $f, "<:raw", $ARGV[0]) or die; local $/; my $t = <$f>; binmode STDOUT; print $t x $ARGV[1]' "$folder/${cfg[source-prefix]}" "$repeat"
      fi
      cat "$source"
    } > "$source.tmp"
    mv "$source.tmp" "$source"
  fi
  [ -n "${cfg[source-size]+x}" ] && truncate -s "${cfg[source-size]}" "$source"

  # The output.
  local output_kind output keep
  output_kind="$(get output new)"
  output="$dir/program"
  keep=$'\x01\x02\x03\x04'
  case "$output_kind" in
    new) ;;
    existing) printf '%s' "$keep" > "$output" ;;
    readonly) printf '%s' "$keep" > "$output"; chmod a-w "$output" ;;
    folder) output="$dir/outfolder"; mkdir -p "$output" ;;
    missing-folder) output="$dir/no/such/folder/program" ;;
  esac
  local arguments
  arguments="$(get arguments '{source} {output}')"
  arguments="${arguments//\{source\}/\"$source\"}"
  arguments="${arguments//\{output\}/\"$output\"}"
  local limit
  if [ -n "${cfg[time-limit]+x}" ]; then
    limit=$(awk "BEGIN { printf \"%d\", ${cfg[time-limit]} * $UBE_TESTS_FACTOR }")
  else
    limit=60000
  fi

  # The compiler and its library.
  local library place ube
  library="$(get library repository)"
  place="$(get library-place up)"
  ube="$UBE_TESTS_WORK/shared/ube/ube"
  if [ "$library" != repository ] || [ "$place" != up ] || [ -n "${cfg[lock-library]+x}" ]; then
    local base="$dir/ube"
    if [ "$place" = up ]; then mkdir -p "$base/ube"; ube="$base/ube/ube"; libplace="$base/std-lib"; else mkdir -p "$base"; ube="$base/ube"; libplace="$base/std-lib"; fi
    cp "$UBE_TESTS_WORK/shared/ube/ube" "$ube"
    case "$library" in
      none) ;;
      repository) cp -r "$UBE_TESTS_ROOT/std-lib" "$libplace" ;;
      *)
        cp -r "$folder/$library" "$libplace"
        # A case's own library made for Windows alone (a win-lib, no lin-lib) gets Linux's part from the repository.
        if [ -d "$libplace/win-lib" ] && [ ! -d "$libplace/lin-lib" ]; then cp -r "$UBE_TESTS_ROOT/std-lib/lin-lib" "$libplace/lin-lib"; fi ;;
    esac
  fi

  # Work folders a stopped compiler left (temp-leftovers): one of a process that has ended, one of the same with a
  # folder inside, one of this script's own process, one not in the compiler's form.
  local temp="${TMPDIR:-/tmp}" ended=''
  if [ "$(get temp-leftovers no)" = yes ]; then
    true & ended=$!; wait "$ended"
    for leftover in "ube-$ended-0-1" "ube-$ended-0-2" "ube-$$-0-1" "ube-$ended-zz-1"; do
      mkdir -p "$temp/$leftover"; echo left > "$temp/$leftover/program.ll"
    done
    mkdir -p "$temp/ube-$ended-0-2/folder"
  fi

  # lock-source and lock-library: Linux has no enforced locks, so the file cannot be read (chmod a-r) instead while
  # the compiler runs.
  local unreadable=''
  [ "$(get lock-source no)" = yes ] && [ -n "$source" ] && unreadable="$source"
  [ -n "${cfg[lock-library]+x}" ] && unreadable="$libplace/${cfg[lock-library]}"
  [ -n "$unreadable" ] && chmod a-r "$unreadable"
  # llvm: the compiler finds LLVM through PATH; none gives it a PATH with no LLVM, no-program one with stand-ins for
  # clang and ld.lld that report success and make nothing.
  local tool_path="$PATH" tool tool_folder="" path_kind=set process_limit=1
  case "$(get llvm system)" in
    system) ;;
    none) tool_path="$UBE_TESTS_WORK/no-llvm"; mkdir -p "$tool_path" ;;
    no-program)
      tool_path="$UBE_TESTS_WORK/no-program-llvm/$name"; mkdir -p "$tool_path"
      for tool in clang ld.lld; do printf '#!/bin/sh\nexit 0\n' > "$tool_path/$tool"; chmod +x "$tool_path/$tool"; done ;;
    not-runnable)
      tool_folder="$UBE_TESTS_WORK/not-runnable-llvm/$name"; mkdir -p "$tool_folder"; tool_path="$tool_folder:$PATH"
      for tool in clang ld.lld; do printf '#!/bin/sh\nexit 0\n' > "$tool_folder/$tool"; chmod a-x "$tool_folder/$tool"; done
      tool_folder="" ;;
    empty-path)
      tool_path=""; tool_folder="$dir/llvm-here"; mkdir -p "$tool_folder"
      for tool in clang ld.lld; do printf '#!/bin/sh\nexit 0\n' > "$tool_folder/$tool"; chmod +x "$tool_folder/$tool"; done ;;
    unset-path) path_kind=unset ;;
    work-folder-gone)
      # A clang that removes the folder it runs in (the compile's temporary folder) and reports success, as another
      # program removing that folder while the compile runs; the next tool can then not be started there (posix_spawn: ENOENT). Its PATH is that folder alone: /bin/rm.
      tool_path="$UBE_TESTS_WORK/work-folder-gone-llvm/$name"; mkdir -p "$tool_path"
      printf '#!/bin/sh\n/bin/rm -rf "$(pwd -P)"\nexit 0\n' > "$tool_path/clang"; printf '#!/bin/sh\nexit 0\n' > "$tool_path/ld.lld"
      chmod +x "$tool_path/clang" "$tool_path/ld.lld" ;;
    not-a-program|dll-missing|dll-fails|commit-limit)
      # Stand-ins the system cannot start (fix round 6 of 0.0.298): not-a-program: files that may be run but are no
      # program (posix_spawn: ENOEXEC); dll-missing: programs that need libube-missing.so, which is nowhere; dll-fails:
      # programs that need libube-fails.so beside them, which is a text file, too short for a library (the loader ends
      # both with 127 and "error while loading shared libraries"); commit-limit (fix round 7): programs that need
      # libube-big.so beside them, which has 1 GB of zeroed data, so that under the compiler-memory-limit (ulimit -v) the
      # loader cannot map it (127 as well; Windows' form ends with 0xC000012D). The programs are made with the system's
      # clang and ld.lld, without a C library.
      tool_path="$UBE_TESTS_WORK/unstartable-llvm/$name"; mkdir -p "$tool_path"
      if [ "$(get llvm system)" = not-a-program ]; then
        printf 'This is a text file, not a program.\n' > "$tool_path/clang"
      else
        local lib=ube-missing; [ "$(get llvm system)" = dll-fails ] && lib=ube-fails
        [ "$(get llvm system)" = commit-limit ] && lib=ube-big
        printf 'char ube_big[0x40000000];\nint ube_dll_function(void) { return ube_big[1]; }\n' > "$tool_path/lib.c"
        printf 'int ube_dll_function(void);\nvoid start(void) { ube_dll_function(); __asm__ volatile ("mov $60, %%eax; xor %%edi, %%edi; syscall"); }\n' > "$tool_path/start.c"
        clang -shared -fPIC -nostdlib -fuse-ld=lld -o "$tool_path/lib$lib.so" "$tool_path/lib.c" > /dev/null 2>&1
        clang -nostdlib -fuse-ld=lld -Wl,--dynamic-linker=/lib64/ld-linux-x86-64.so.2 -Wl,-e,start -Wl,-rpath,'$ORIGIN' \
          -o "$tool_path/clang" "$tool_path/start.c" -L"$tool_path" -l$lib > /dev/null 2>&1 || reasons+=("llvm = $(get llvm system): the stand-in could not be made with clang and ld.lld")
        rm -f "$tool_path/lib.c" "$tool_path/start.c"
        [ "$lib" = ube-big ] || rm -f "$tool_path/lib$lib.so"
        [ "$lib" = ube-fails ] && printf 'This is a text file, not a library.\n' > "$tool_path/lib$lib.so"
      fi
      chmod +x "$tool_path/clang"; cp "$tool_path/clang" "$tool_path/ld.lld" ;;
    no-memory)
      # Windows' stand-ins ask for more memory than the job lets them have. Here the compiler may start no process
      # (ulimit -u 1, set in the compiler's own shell just before it starts): posix_spawn fails with EAGAIN.
      path_kind=no-process ;;
    empty-path-none) tool_path=""; tool_folder="$dir/no-llvm-here"; mkdir -p "$tool_folder" ;;
    unset-path-none)
      # No PATH, and the folders a shell searches without one hidden (an empty folder mounted over each, in a mount
      # namespace of the compiler's own: unshare -r -m, no root needed), so no LLVM is found there.
      path_kind=unset-none; mkdir -p "$UBE_TESTS_WORK/empty-folder"
      command -v unshare > /dev/null || reasons+=('unset-path-none needs util-linux'"'"'s unshare') ;;
    *) reasons+=("case.txt: unknown llvm '$(get llvm system)'") ;;
  esac
  # compiler-process-limit: the user's processes (ulimit -u), set as for no-memory in the compiler's own shell just before
  # it starts; the user has more than one already, so 1 lets the compiler start none (posix_spawn: EAGAIN).
  if [ -n "${cfg[compiler-process-limit]+x}" ]; then
    path_kind=no-process; process_limit="${cfg[compiler-process-limit]}"
  fi
  # tool-stack-limit (linux-tool-stack-limit in a case): the compiler starts with this soft stack limit (ulimit -S -s, in
  # KB), and stand-ins for clang and ld.lld first in its PATH write the soft stack limit they got into ube-tool-stacks,
  # then start the real tools: each must have the compiler's (until 0.0.298 they got the 64 MB every UBE program on Linux
  # raises its own limit to).
  local tool_stack='' stack_folder real
  if [ -n "${cfg[tool-stack-limit]+x}" ]; then
    tool_stack="${cfg[tool-stack-limit]}"
    stack_folder="$UBE_TESTS_WORK/stack-llvm/$name"; mkdir -p "$stack_folder"
    rm -f "$dir/ube-tool-stacks"
    for tool in clang ld.lld; do
      real="$(PATH="$tool_path" command -v "$tool")"
      [ -z "$real" ] && reasons+=("tool-stack-limit: no $tool in the PATH")
      printf '#!/bin/sh\necho "%s $(ulimit -S -s)" >> "%s"\nexec "%s" "$@"\n' "$tool" "$dir/ube-tool-stacks" "$real" > "$stack_folder/$tool"
      chmod +x "$stack_folder/$tool"
    done
    tool_path="$stack_folder:$tool_path"
  fi

  local started finished stdout_file="$dir/ube-compiler-out" stderr_file="$dir/ube-compiler-err" code
  started=$(date +%s%N)
  local path_setting='PATH="$tool_path"'
  [ "$path_kind" = unset ] && path_setting='-u PATH'
  local hide=''
  if [ "$path_kind" = unset-none ]; then
    hide='unshare -r -m bash -c '"'"'for f in /usr/local/sbin /usr/local/bin /usr/sbin /usr/bin /sbin /bin; do if [ -d "$f" ] && [ ! -L "$f" ]; then mount --bind "$0" "$f" || exit 99; fi; done; unset PATH; exec "$@"'"'"' "$UBE_TESTS_WORK/empty-folder"'
    path_setting='-u PATH'
  fi
  [ "$path_kind" = no-process ] && hide='bash -c '"'"'ulimit -u '"$process_limit"' || exit 99; exec "$@"'"'"' ulimit-u'
  (
    [ -n "$tool_folder" ] && cd "$tool_folder"
    # compiler-memory-limit: address space, as program-memory-limit, with 16 MB more for the compiler's code and libc.
    # A limit that cannot be set fails the case (the compiler would run without it): ube-limit-failed, read below.
    if [ -n "${cfg[compiler-memory-limit]+x}" ]; then
      ulimit -v $(( (${cfg[compiler-memory-limit]} + 16) * 1024 )) || { : > "$dir/ube-limit-failed"; exit 125; }
    fi
    if [ -n "$tool_stack" ]; then ulimit -S -s "$tool_stack" || { : > "$dir/ube-limit-failed"; exit 125; }; fi
    eval "timeout -s KILL $((limit / 1000 + 1)) env $path_setting $hide \"\$ube\" $arguments"
  ) > "$stdout_file" 2> "$stderr_file" < /dev/null
  code=$?
  if [ -e "$dir/ube-limit-failed" ]; then
    reasons+=("compiler-memory-limit or tool-stack-limit could not be set (ulimit): the compiler did not run")
    rm -f "$dir/ube-limit-failed"
  fi
  if [ -n "$tool_stack" ]; then
    if [ ! -s "$dir/ube-tool-stacks" ]; then
      reasons+=('tool-stack-limit: no LLVM tool was started')
    else
      local wrong
      wrong="$(awk -v want="$tool_stack" '$2 != want' "$dir/ube-tool-stacks" | tr '\n' ';')"
      [ -n "$wrong" ] && reasons+=("tool-stack-limit: the tools got another stack limit than the compiler's $tool_stack KB: $wrong")
    fi
  fi
  [ -n "$unreadable" ] && chmod u+r "$unreadable"
  finished=$(date +%s%N)
  local ms=$(( (finished - started) / 1000000 ))
  if [ -n "$ended" ]; then
    [ -d "$temp/ube-$ended-0-1" ] && reasons+=('the work folder of a compiler that ended was left in the temporary folder')
    for kept in "ube-$ended-0-2" "ube-$$-0-1" "ube-$ended-zz-1"; do
      [ -f "$temp/$kept/program.ll" ] || reasons+=("the temporary folder's $kept was removed; it must be kept")
    done
    rm -rf "$temp/ube-$ended-0-1" "$temp/ube-$ended-0-2" "$temp/ube-$$-0-1" "$temp/ube-$ended-zz-1"
  fi
  if [ "$ms" -gt "$limit" ]; then
    reasons+=("compiler stopped or took $ms ms, the limit is $limit ms")
  else
    local want
    want="$(get compiler-exit '')"
    [ -n "$want" ] && [ "$code" -ne "$want" ] && reasons+=("compiler exit code $code, expected $want")
    [ "$code" -ge 3 ] && reasons+=("compiler exit code $code means a fault in UBE or a crash")
  fi
  [ -s "$stdout_file" ] && reasons+=("compiler wrote to standard output: $(head -c 300 "$stdout_file")")
  local message text
  for message in "${messages[@]+"${messages[@]}"}"; do
    text="${message//\{source\}/$source}"
    text="${text//\{output\}/$output}"
    grep -qF -- "$text" "$stderr_file" || reasons+=("message missing: '$text'")
  done
  [ "$(get no-message no)" = yes ] && [ -s "$stderr_file" ] && reasons+=("unexpected message: $(head -c 300 "$stderr_file")")
  [ "${#messages[@]}" -gt 0 ] && [ "${#reasons[@]}" -gt 0 ] && reasons+=("the compiler said: $(head -c 500 "$stderr_file")")

  # The output file afterwards.
  if [ "$code" -ne 0 ]; then
    [ "$output_kind" = new ] && [ -e "$output" ] && reasons+=('a failed compile left an output file behind')
    if [ "$output_kind" = existing ] || [ "$output_kind" = readonly ]; then
      [ "$(cat "$output")" = "$keep" ] || reasons+=('a failed compile changed the existing output file')
    fi
  fi
  [ "$output_kind" = readonly ] && chmod u+w "$output"

  # The made program.
  if [ -n "${cfg[program-exit]+x}" ] && [ "$code" -eq 0 ]; then
    if [ ! -f "$output" ]; then
      reasons+=('the compiler reported success but made no program')
    else
      local input="/dev/null" program_code out="$dir/ube-program-out" t0 t1
      [ -n "${cfg[program-input]+x}" ] && input="$folder/${cfg[program-input]}"
      t0=$(date +%s%N)
      (
        cd "$dir"
        export LANG="$UBE_TESTS_LOCALE" LC_ALL="$UBE_TESTS_LOCALE"
        local program_arguments
        program_arguments="$(get program-arguments '')"
        program_arguments="${program_arguments//\{repository\}/$(printf '%q' "$UBE_TESTS_ROOT")}"
        program_arguments="${program_arguments//\{case\}/$(printf '%q' "$folder")}"
        eval "set -- $program_arguments"
        if [ "$(get program-console no)" = yes ]; then
          # A terminal of its own (a pseudo-terminal that script makes, its echo on as a terminal's is): what the
          # case types (program-input) is typed once the program waits for it (asleep in the terminal's read,
          # wait_woken; at most 5 s), as a user types; the output is what the terminal got: the program's text with
          # the terminal's CR LF, its colour sequences and the echo of what was typed.
          local command_line="$output" argument
          for argument in "$@"; do command_line="$command_line $(printf '%q' "$argument")"; done
          run_on_terminal "$command_line" "$input" "$out" "$dir/ube-program-exit" ahead "$output"
          # program-console-typed: once more, each part typed after the program waits for it (run_on_terminal).
          if [ -n "${cfg[program-console-typed]+x}" ]; then
            run_on_terminal "$command_line" "$input" "$dir/ube-program-typed-out" "$dir/ube-program-typed-exit" typed "$output"
          fi
        elif [ -n "${cfg[program-memory-limit]+x}" ]; then
          # Address space, not committed memory as on Windows: the limit plus 16 MB for the program's code, libc and
          # the loader (a UBE program starts in about 4 MB; measured 2026-12-16).
          # Its standard input is its program-input, as in run-tests.ps1 (since 0.0.225; /dev/null without one).
          # A limit that cannot be set fails the case (the program would run without it): ube-limit-failed, read below.
          ulimit -v $(( (${cfg[program-memory-limit]} + 16) * 1024 )) || { : > "$dir/ube-limit-failed"; echo 125 > "$dir/ube-program-exit"; exit 125; }
          # Its standard error is kept for program-error (0.0.300: the message of an error that ends it).
          timeout -s KILL 10 "$output" "$@" < "$input" > /dev/null 2> "$dir/ube-program-err"
          echo $? > "$dir/ube-program-exit"
        elif [ "$(get program-error-closed no)" = yes ]; then
          # No standard error and no standard input (closed), standard output to its file (0.0.300).
          timeout -s KILL 10 "$output" "$@" <&- > "$out" 2>&-
          echo $? > "$dir/ube-program-exit"
        elif [ "$(get program-output-missing no)" = yes ]; then
          # No standard output and no standard input (closed), standard error for program-error (0.0.300).
          timeout -s KILL 10 "$output" "$@" <&- >&- 2> "$dir/ube-program-err"
          echo $? > "$dir/ube-program-exit"
          : > "$out"
        elif [ "$(get program-output-closed no)" = yes ]; then
          timeout -s KILL 10 "$output" "$@" < "$input" 2>/dev/null | true
          echo "${PIPESTATUS[0]}" > "$dir/ube-program-exit"
          : > "$out"
        elif [ "$(get program-input-open no)" = yes ]; then
          rm -f "$dir/ube-fifo"; mkfifo "$dir/ube-fifo"
          timeout -s KILL 10 "$output" "$@" < "$dir/ube-fifo" > "$out" 2>/dev/null &
          local pid=$!
          exec 3> "$dir/ube-fifo"
          cat "$input" >&3
          wait "$pid"; echo $? > "$dir/ube-program-exit"
          exec 3>&-
        else
          # program-stack-limit (linux-program-stack-limit in a case): the program starts with this stack limit in KB,
          # soft and hard (ulimit -s), so it cannot raise it (0.0.300 fix round 4).
          if [ -n "${cfg[program-stack-limit]+x}" ]; then
            ulimit -s "${cfg[program-stack-limit]}" || { : > "$dir/ube-limit-failed"; echo 125 > "$dir/ube-program-exit"; exit 125; }
          fi
          # program-environment (linux-program-environment in a case): about this many KB more of environment, in
          # variables UBE_FILL_<n> of 100000 bytes each (the most one may have is 128 KB), which the system puts on the
          # program's stack above its first frame (0.0.300 fix round 4).
          if [ -n "${cfg[program-environment]+x}" ]; then
            local fill fills
            fill="$(head -c 100000 /dev/zero | tr '\0' x)"
            for (( fills = 1; fills * 100 <= ${cfg[program-environment]}; fills++ )); do export "UBE_FILL_$fills=$fill"; done
          fi
          timeout -s KILL 10 "$output" "$@" < "$input" > "$out" 2> "$dir/ube-program-err"
          echo $? > "$dir/ube-program-exit"
        fi
      )
      t1=$(date +%s%N)
      if [ -e "$dir/ube-limit-failed" ]; then
        reasons+=("program-memory-limit or program-stack-limit could not be set (ulimit): the program did not run")
        rm -f "$dir/ube-limit-failed"
      fi
      program_code="$(cat "$dir/ube-program-exit")"
      local want_exit=$(( ${cfg[program-exit]} & 255 ))
      # Each run on its own (a program-console case runs twice with program-console-typed): one stopped after 10 s.
      local run_ms=$(( (t1 - t0) / 1000000 )) typed_ms=0
      if [ "$(get program-console no)" = yes ]; then
        run_ms="$(cat "$dir/ube-program-exit.ms" 2>/dev/null || echo 0)"
        [ -f "$dir/ube-program-typed-exit.ms" ] && typed_ms="$(cat "$dir/ube-program-typed-exit.ms")"
        [ -f "$dir/ube-program-exit.fallback" ] && reasons+=("typed ahead: $(tr "\n" " " < "$dir/ube-program-exit.fallback")")
        [ -f "$dir/ube-program-typed-exit.fallback" ] && reasons+=("typed after each prompt: $(tr "\n" " " < "$dir/ube-program-typed-exit.fallback")")
      fi
      if [ "$typed_ms" -ge 9900 ]; then
        reasons+=('typed after each prompt, the made program was stopped after 10 s')
      fi
      if [ "$run_ms" -ge 9900 ]; then
        reasons+=('the made program was stopped after 10 s')
      elif [ "$program_code" -ne "${cfg[program-exit]}" ]; then
        if [ "$program_code" -eq "$want_exit" ]; then notes+=(exit); else reasons+=("the made program's exit code is $program_code, expected ${cfg[program-exit]}"); fi
      fi
      if [ -n "${cfg[program-size-max]+x}" ]; then
        local size; size=$(stat -c %s "$output")
        [ "$size" -gt "${cfg[program-size-max]}" ] && reasons+=("the made program has $size bytes, at most ${cfg[program-size-max]} expected")
      fi
      if [ -n "${cfg[program-imports]+x}" ]; then
        if [ -z "${cfg[linux-program-imports]+x}" ]; then
          reasons+=('program-imports is Windows'"'"' list: the case needs linux-program-imports')
        else
          # The libraries it needs, then the names it takes from them (undefined dynamic symbols, without versions).
          local reader=readelf needed names imports
          command -v readelf > /dev/null || reader=llvm-readelf
          needed="$("$reader" -d "$output" | sed -n 's/.*(NEEDED).*\[\(.*\)\].*/\1/p' | tr '\n' ' ' | sed 's/ $//')"
          names="$("$reader" --dyn-syms -W "$output" | awk '$7 == "UND" && $8 != "" { sub(/@.*/, "", $8); print $8 }' | LC_ALL=C sort | paste -sd, - | sed 's/,/, /g')"
          imports="$needed: $names"
          [ "$imports" = "${cfg[program-imports]}" ] || reasons+=("the made program imports '$imports', expected '${cfg[program-imports]}'")
        fi
      fi
      if [ -n "${cfg[program-imports-known]+x}" ]; then
        if [ -z "${cfg[linux-program-imports-known]+x}" ]; then
          reasons+=('program-imports-known is Windows'"'"' form: the case needs linux-program-imports-known')
        else
          # "<list under tests/cases> <library> <highest version>": the program needs no library but that one, and each
          # name it takes has a default version in the list (objdump -T's form, "name GLIBC_2.x") no newer than that.
          local known_list known_library known_highest reader=readelf needed unknown
          read -r known_list known_library known_highest <<< "${cfg[program-imports-known]}"
          command -v readelf > /dev/null || reader=llvm-readelf
          if [ ! -f "$UBE_TESTS_CASES/$known_list" ]; then
            reasons+=("program-imports-known: no list $known_list")
          else
            needed="$("$reader" -d "$output" | sed -n 's/.*(NEEDED).*\[\(.*\)\].*/\1/p' | grep -v -x -F "$known_library" | tr '\n' ' ' | sed 's/ $//')"
            [ -z "$needed" ] || reasons+=("the made program needs $needed, besides $known_library")
            unknown="$("$reader" --dyn-syms -W "$output" | awk '$7 == "UND" && $8 != "" { sub(/@.*/, "", $8); print $8 }' | LC_ALL=C sort -u |
              awk -v highest="$known_highest" 'NR == FNR { if ($2 ~ /^GLIBC_/) version[$1] = substr($2, 7); next }
                function newer(a, b,   x, y, n, i) { n = split(a, x, "."); split(b, y, "."); for (i = 1; i <= n; i++) { if ((x[i] + 0) != (y[i] + 0)) return ((x[i] + 0) > (y[i] + 0)); } return 0 }
                { if (!($1 in version)) print $1 " (not in the list)"; else if (newer(version[$1], highest)) print $1 " (" version[$1] ")"; n++ }
                END { if (n == 0) print "(none: no dynamic symbols read)" }' "$UBE_TESTS_CASES/$known_list" - | paste -sd, - | sed 's/,/, /g')"
            [ -z "$unknown" ] || reasons+=("the made program takes names newer than $known_highest or not in $known_list: $unknown")
          fi
        fi
      fi
      if [ -n "${cfg[program-memory-limit]+x}" ]; then
        :
      elif [ -n "${cfg[program-output]+x}" ]; then
        if ! cmp -s "$out" "$folder/${cfg[program-output]}"; then
          if cmp -s "$out" <(sed 's/\r$//' "$folder/${cfg[program-output]}"); then notes+=(lf); else reasons+=("the made program's output differs$(first_difference "$out" "$folder/${cfg[program-output]}"): '$(head -c 400 "$out")'"); fi
        fi
        if [ -n "${cfg[program-console-typed]+x}" ]; then
          local typed_code; typed_code="$(cat "$dir/ube-program-typed-exit")"
          [ "$typed_code" -ne "$want_exit" ] && reasons+=("typed after each prompt, the made program's exit code is $typed_code, expected ${cfg[program-exit]}")
          cmp -s "$dir/ube-program-typed-out" "$folder/${cfg[program-console-typed]}" || reasons+=("typed after each prompt, the made program's output differs: '$(head -c 400 "$dir/ube-program-typed-out")'")
        fi
      elif [ -n "${cfg[program-output-length]+x}" ]; then
        local length; length=$(stat -c %s "$out")
        [ "$length" -ne "${cfg[program-output-length]}" ] && reasons+=("the made program wrote $length bytes, expected ${cfg[program-output-length]}")
      elif [ -s "$out" ]; then
        reasons+=("the made program wrote output: '$(head -c 300 "$out")'")
      fi
      # program-error: the made program's standard error (0.0.300: the message of an error that ends it; read in the plain run).
      if [ -n "${cfg[program-error]+x}" ]; then
        if ! cmp -s "$dir/ube-program-err" <(sed 's/\r$//' "$folder/${cfg[program-error]}"); then
          reasons+=("the made program's standard error differs: '$(head -c 400 "$dir/ube-program-err" 2>/dev/null)'")
        fi
      elif [ -f "$dir/ube-program-err" ] && grep -Eq '^Run-time error -?[0-9]+' "$dir/ube-program-err"; then
        # Without program-error, a made program that ends with an error no handler took fails the case (0.0.300): its
        # exit code 1 must not pass a case that expects 1 for its own reasons.
        reasons+=("the made program ended with a run-time error no handler took: '$(head -c 400 "$dir/ube-program-err")'")
      fi
      local spec written expected
      for spec in "${files[@]+"${files[@]}"}"; do
        written="$dir/${spec%% *}"
        expected="$folder/$(echo "${spec#* }" | sed 's/^[[:space:]]*//;s/[[:space:]]*$//')"
        if [ ! -f "$written" ]; then
          reasons+=("the made program wrote no file ${spec%% *}")
        elif ! cmp -s "$written" "$expected"; then
          if cmp -s "$written" <(sed 's/\r$//' "$expected"); then notes+=(lf); else reasons+=("the file ${spec%% *} the made program wrote differs from ${spec#* }"); fi
        fi
      done
    fi
  fi

  if [ "${#reasons[@]}" -gt 0 ]; then
    # Its whole work folder (the made program, its output and standard error, the compiler's) is kept, so a failure that
    # comes only now and then shows all of what differed.
    local kept="${TMPDIR:-/tmp}/ube-test-failures/$name"
    rm -rf "$kept"
    if mkdir -p "$(dirname "$kept")" && cp -r "$dir" "$kept" 2>/dev/null; then reasons+=("its files are kept in $kept"); fi
    { printf 'FAIL %s:' "$name"; printf ' %s |' "${reasons[@]}"; echo; } > "$result"
  elif [ "${#notes[@]}" -gt 0 ]; then
    echo "LINUX $name: $(printf '%s\n' "${notes[@]}" | sort -u | tr '\n' ' ')" > "$result"
  else
    echo "PASS $name $ms" > "$result"
  fi
  rm -rf "$dir"
}
# The never-crash test, as run-tests.ps1's: the same damaged inputs from the same seed (make_damaged_inputs is a copy of
# its New-DamagedInputs and of .NET's System.Random; change both together), each given to the compiler, which must
# never crash or hang. Writes input number i into $3/i/ (one Program.bas, or a project's files) and a line
# "<i> TAB <name> TAB <its source, below that folder> TAB <memory limit>" into $3/list. $1: the cases folder, $2: the
# seed. The memory limit is the compiler-memory-limit (MB) of the case a damaged copy was made from, empty for none
# (0.0.297; run-tests.ps1's Get-CaseMemoryLimit): crash_input gives the compiler that limit, as run_case does.
make_damaged_inputs() {
  perl - "$1" "$2" "$3" <<'PERL'
use strict;
use warnings;
use File::Find;
use File::Path qw(make_path);
my ($cases, $seed, $out) = @ARGV;
$cases =~ s{/+$}{};
# .NET Framework's System.Random (the subtractive generator of Numerical Recipes), as PowerShell 5.1 has it.
my $MBIG = 2147483647;
my @state = (0) x 56;
my ($inext, $inextp) = (0, 21);
sub int32 { my $v = $_[0] % 4294967296; return ($v >= 2147483648) ? ($v - 4294967296) : $v; }
{
  my $mj = int32(161803398 - (($seed == -2147483648) ? $MBIG : abs($seed)));
  my $mk = 1;
  $state[55] = $mj;
  for my $i (1 .. 54) {
    my $ii = (21 * $i) % 55;
    $state[$ii] = $mk;
    $mk = int32($mj - $mk);
    $mk += $MBIG if ($mk < 0);
    $mj = $state[$ii];
  }
  for my $k (1 .. 4) {
    for my $i (1 .. 55) {
      $state[$i] = int32($state[$i] - $state[1 + (($i + 30) % 55)]);
      $state[$i] += $MBIG if ($state[$i] < 0);
    }
  }
}
sub sample {
  $inext = 1 if (++$inext >= 56);
  $inextp = 1 if (++$inextp >= 56);
  my $r = int32($state[$inext] - $state[$inextp]);
  $r-- if ($r == $MBIG);
  $r += $MBIG if ($r < 0);
  $state[$inext] = $r;
  return $r;
}
my $step = 1.0 / $MBIG;
# Random.Next(min, max): (int)(Sample() * range) + min, Sample() being InternalSample() * (1.0 / MBIG).
sub below { my ($min, $max) = @_; return int((sample() * $step) * ($max - $min)) + $min; }
# Three bytes changed at random places. PowerShell works out the right side of $a[$i] = $v first: the value, then
# the place.
sub changed { my @b = unpack('C*', $_[0]); for (1 .. 3) { my $v = below(0, 256); $b[below(0, scalar @b)] = $v; } return pack('C*', @b); }
sub slurp { open(my $f, '<:raw', $_[0]) or die "cannot read $_[0]: $!\n"; local $/; my $t = <$f>; close $f; return defined($t) ? $t : ''; }
# The compiler-memory-limit of a case, as run-tests.ps1's Read-Case reads it (the key in any case, the last line that
# gives it), '' for none.
sub memory_limit {
  my $path = "$cases/$_[0]/case.txt";
  return '' unless (-f $path);
  my $limit = '';
  for my $line (split(/\r?\n/, slurp($path))) {
    $line =~ s/^\s+|\s+$//g;
    next if ($line eq '' || substr($line, 0, 1) eq '#');
    $limit = $1 if ($line =~ /^compiler-memory-limit\s*=\s*(\d+)$/i);
  }
  return $limit;
}
make_path($out);
open(my $list, '>:raw', "$out/list") or die "cannot write $out/list: $!\n";
my $index = 0;
sub add {
  my ($name, $files, $source, $limit) = @_;
  $limit = '' unless (defined $limit);
  my $dir = "$out/$index";
  for my $relative (keys %$files) {
    my $path = "$dir/$relative";
    (my $parent = $path) =~ s{/[^/]*$}{};
    make_path($parent);
    open(my $f, '>:raw', $path) or die "cannot write $path: $!\n";
    print $f $files->{$relative};
    close $f;
  }
  print $list "$index\t$name\t$source\t$limit\n";
  $index++;
}
for my $i (1 .. 40) {
  my $length = below(1, 3000);
  add("random-bytes-$i", { 'Program.bas' => pack('C*', map { sample() % 256 } 1 .. $length) }, 'Program.bas');
}
# The cases' files in ordinal order of their paths below the cases folder, written with /.
my @all;
find({ no_chdir => 1, wanted => sub { push @all, substr($File::Find::name, length($cases) + 1) if (-f $File::Find::name); } }, $cases);
@all = sort @all;
for my $relative (grep { /\.bas$/i } @all) {
  my $original = slurp("$cases/$relative");
  next if (length($original) < 2);
  my ($folder) = ($relative =~ m{([^/]+)/[^/]+$});
  my ($case) = ($relative =~ m{^([^/]+)/});
  my $limit = memory_limit($case);
  for (1 .. 2) {
    my $cut = below(1, length($original));
    add("cut-$folder-$cut", { 'Program.bas' => substr($original, 0, $cut) }, 'Program.bas', $limit);
  }
  add("changed-$folder", { 'Program.bas' => changed($original) }, 'Program.bas', $limit);
}
# Projects: every file of the case comes along; once the project file and once a module is damaged.
for my $project (grep { /\.ube$/i } @all) {
  my ($case, $name) = ($project =~ m{^([^/]+)/(.+)$});
  my %files;
  for my $relative (grep { index($_, "$case/") == 0 } @all) {
    my $inside = substr($relative, length($case) + 1);
    $files{$inside} = slurp("$cases/$relative") if (lc($inside) ne 'case.txt');
  }
  my @modules = sort grep { /\.bas$/i } keys %files;
  for my $target ($name, @modules ? $modules[0] : ()) {
    my $original = $files{$target};
    next if (length($original) < 2);
    my $cut = below(1, length($original));
    my $damaged = changed($original);
    (my $file = $target) =~ s{^.*/}{};
    for my $variant (["cut-$cut", substr($original, 0, $cut)], ['changed', $damaged]) {
      my %copy = %files;
      $copy{$target} = $variant->[1];
      add("project-$case-$variant->[0]-$file", \%copy, $name, memory_limit($case));
    }
  }
}
my $main = "Function Main() As Long\r\n  Main = %s\r\nEnd Function\r\n";
add('signs-100000', { 'Program.bas' => sprintf($main, ('- ' x 100000) . '1') }, 'Program.bas');
add('digits-100000', { 'Program.bas' => sprintf($main, '7' x 100000) }, 'Program.bas');
add('line-of-2MB', { 'Program.bas' => 'x' x 2097152 }, 'Program.bas');
add('line-ends-1000000', { 'Program.bas' => "\r\n" x 1000000 }, 'Program.bas');
add('sub-main-100000', { 'Program.bas' => "Sub Main()\r\n" x 100000 }, 'Program.bas');
add('assignments-10000', { 'Program.bas' => "Function Main() As Long\r\n" . ("  Main = 1\r\n" x 10000) . "End Function\r\n" }, 'Program.bas');
add('string-of-1MB', { 'Program.bas' => 'Attribute VB_Name = "' . ('s' x 1048576) . '"' }, 'Program.bas');
close $list;
PERL
}

# Gives one damaged input (a line of the list) to the compiler: it must end within 20 s with exit code 0, 1 or 2,
# write nothing to standard output, say why when it refuses (a message on standard error), and make the program when
# it reports success. A crash ends it by a signal: exit code 128 + the signal. A failing input is kept, its folder in
# ${TMPDIR:-/tmp}/ube-never-crash-failures/<name> (run-tests.ps1 keeps the source alone, <name>.bas, in its temp). A
# damaged copy of a case with a compiler-memory-limit gets that limit (ulimit -v, 16 MB more, as run_case sets it), the
# same as in run-tests.ps1: its linux-compiler-memory-limit is not read, so a copy of string-const-out-of-memory-no-limit
# gets its 1024 MB on Linux too, where the case itself runs without a limit.
crash_input() {
  local index name source limit
  IFS=$'\t' read -r index name source limit <<< "$1"
  local dir="$UBE_TESTS_WORK/never-crash/$index" result="$UBE_TESTS_WORK/never-crash-results/$index"
  local started finished ms code problem='' keep="${TMPDIR:-/tmp}/ube-never-crash-failures"
  started=$(date +%s%N)
  (
    if [ -n "$limit" ]; then ulimit -v $(( (limit + 16) * 1024 )) || exit 125; fi
    exec timeout -s KILL 20 "$UBE_TESTS_CRASH_COMPILER" "$dir/$source" "$dir/program"
  ) > "$dir.out" 2> "$dir.err" < /dev/null
  code=$?
  finished=$(date +%s%N)
  ms=$(( (finished - started) / 1000000 ))
  if [ "$ms" -ge 20000 ]; then
    problem='stopped after 20000 ms'
  elif [ "$code" -gt 2 ]; then
    problem="exit code $code"
    [ "$code" -gt 128 ] && problem="$problem (signal $((code - 128)), SIG$(kill -l $((code - 128)) 2>/dev/null))"
    problem="$problem: $(head -c 300 "$dir.err" | tr '\n' ' ')"
  elif [ -s "$dir.out" ]; then
    problem='wrote to standard output'
  elif [ "$code" -ne 0 ] && [ ! -s "$dir.err" ]; then
    problem="exit code $code without a message"
  elif [ "$code" -eq 0 ] && [ ! -f "$dir/program" ]; then
    problem='reported success but made no program'
  fi
  if [ -n "$problem" ]; then
    mkdir -p "$keep"
    rm -rf "${keep:?}/${name:?}"
    rm -f "$dir/program"
    cp -r "$dir" "$keep/$name"
    echo "FAIL never-crash $name (seed $UBE_TESTS_SEED): $problem. Input kept in $keep/$name" > "$result"
  else
    echo OK > "$result"
  fi
  rm -rf "${dir:?}" "$dir.out" "$dir.err"
}

export -f run_case run_on_terminal find_program crash_input first_difference

mkdir -p "$work/run" "$work/results"
started=$(date +%s)
( cd "$cases" && for folder in */; do
    name="${folder%/}"
    [ -f "$name/case.txt" ] || continue
    if [ -n "$only" ]; then case "$name" in $only) ;; *) continue ;; esac; fi
    echo "$name"
  done ) > "$work/list"
# The speed tests (cases with a time-limit of their own) run alone after the others, as in run-tests.ps1, so the
# others do not slow them.
: > "$work/list-timed"; : > "$work/list-rest"
while IFS= read -r name; do
  if grep -qE '^[[:space:]]*(linux-)?time-limit[[:space:]]*=' "$cases/$name/case.txt"; then echo "$name" >> "$work/list-timed"; else echo "$name" >> "$work/list-rest"; fi
done < "$work/list"
xargs -a "$work/list-rest" -P "$jobs" -I{} bash -c 'run_case "$1"' _ {}
# The never-crash test after the cases and before the speed tests (with -o, or a seed below 0, it is left out, as in
# run-tests.ps1). It counts as one more case.
crash_line=''
crash_failed=0
if [ -z "$only" ] && [ "$seed" -ge 0 ]; then
  crash_started=$(date +%s)
  mkdir -p "$work/never-crash-results"
  if ! make_damaged_inputs "$cases" "$seed" "$work/never-crash"; then
    crash_line="FAIL never-crash (seed $seed): the damaged inputs could not be made"
    crash_failed=1
  else
    export UBE_TESTS_SEED="$seed" UBE_TESTS_CRASH_COMPILER="$work/shared/ube/ube"
    xargs -a "$work/never-crash/list" -d '\n' -P "$jobs" -I{} bash -c 'crash_input "$1"' _ {}
    crash_count=$(wc -l < "$work/never-crash/list")
    crash_results=$(cat "$work/never-crash-results"/* 2>/dev/null | wc -l)
    crash_failures=$(cat "$work/never-crash-results"/* 2>/dev/null | grep -c '^FAIL')
    cat "$work/never-crash-results"/* 2>/dev/null | grep '^FAIL' | sort
    # An input without a result: the script stopped in it.
    crash_failures=$(( crash_failures + crash_count - crash_results ))
    [ "$crash_results" -lt "$crash_count" ] && echo "FAIL never-crash: $(( crash_count - crash_results )) inputs have no result (the script stopped in them)"
    crash_line="Never-crash test (seed $seed): $(( crash_count - crash_failures )) of $crash_count damaged inputs handled, $(( $(date +%s) - crash_started )) s."
    [ "$crash_failures" -gt 0 ] && crash_failed=1
  fi
fi
xargs -a "$work/list-timed" -P 1 -I{} bash -c 'run_case "$1"' _ {}
# tests/memory-limits.sh after the speed tests and alone (its compiles have time limits, and run under ulimit -v): the
# memory-limit sweep, one more case named memory-limits (-o selects it by that name).
limits_line=''
limits_code=''
if [ -z "$only" ] || [[ memory-limits == $only ]]; then
  limits_started=$(date +%s)
  bash "$here/memory-limits.sh" "$work/shared/ube/ube" > "$work/memory-limits.txt" 2>&1
  limits_code=$?
  limits_line="Memory-limit sweep (tests/memory-limits.sh): $(tail -1 "$work/memory-limits.txt"), $(( $(date +%s) - limits_started )) s."
fi
# tests/memory-swap.sh after the speed tests and alone, since it fills the machine's memory and swap (with -o it is
# left out, as the never-crash test). It counts as one more case: passed, left out (the machine cannot run a part of it;
# its reasons are said) or failed.
swap_line=''
swap_code=''
if [ -z "$only" ]; then
  swap_started=$(date +%s)
  bash "$here/memory-swap.sh" "$work/shared/ube/ube" > "$work/memory-swap.txt" 2>&1
  swap_code=$?
  swap_line="Memory test (tests/memory-swap.sh): $(tail -1 "$work/memory-swap.txt"), $(( $(date +%s) - swap_started )) s."
fi
total=$(wc -l < "$work/list")
passed=$(cat "$work/results"/* 2>/dev/null | grep -c '^PASS')
linux=$(cat "$work/results"/* 2>/dev/null | grep -c '^LINUX')
skipped=$(cat "$work/results"/* 2>/dev/null | grep -c '^SKIP')
failed=$(( total - passed - linux - skipped ))
if [ -n "$crash_line" ]; then
  total=$(( total + 1 ))
  if [ "$crash_failed" -eq 0 ]; then passed=$(( passed + 1 )); else failed=$(( failed + 1 )); fi
fi
if [ -n "$limits_line" ]; then
  total=$(( total + 1 ))
  if [ "$limits_code" -eq 0 ]; then passed=$(( passed + 1 )); else failed=$(( failed + 1 )); fi
fi
if [ -n "$swap_line" ]; then
  total=$(( total + 1 ))
  case "$swap_code" in
    0) passed=$(( passed + 1 )) ;;
    2) skipped=$(( skipped + 1 )) ;;
    *) failed=$(( failed + 1 )) ;;
  esac
fi
cat "$work/results"/* 2>/dev/null | grep '^FAIL' | sort
for name in $(cat "$work/list"); do [ -f "$work/results/$name" ] || echo "FAIL $name: no result (the script stopped in it)"; done
[ -n "$crash_line" ] && echo "$crash_line"
if [ -n "$limits_line" ]; then
  [ "$limits_code" -eq 0 ] || echo "FAIL memory-limits: exit code $limits_code"
  sed 's/^/  /' "$work/memory-limits.txt"
  echo "$limits_line"
fi
if [ -n "$swap_line" ]; then
  case "$swap_code" in
    0) ;;
    2) echo "SKIP memory-swap: a part this machine cannot run was left out" ;;
    *) echo "FAIL memory-swap: exit code $swap_code" ;;
  esac
  sed 's/^/  /' "$work/memory-swap.txt"
  echo "$swap_line"
fi
echo "$passed of $total cases passed; $linux differ only as Linux does; $skipped left out on Linux; $failed failed. $(( $(date +%s) - started )) s."
echo "Results: $work/results"
[ "$failed" -eq 0 ]
