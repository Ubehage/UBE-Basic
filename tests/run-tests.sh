#!/bin/bash
# Runs UBE's test cases on Linux and reports every failure and the total: the Linux version of run-tests.ps1,
# for a compiler built for Linux (bootstrap/UBELinux.ube). It reads the same case.txt keys (run-tests.ps1's
# head says what each means).
#
# Usage: tests/run-tests.sh -c <path to ube> [-o <name, may use * and ?>] [-j <jobs>] [-l <locale>] [-t <factor>]
# -j: how many cases run at once (default: the processors). -l: the locale the made programs run with (LANG and
# LC_ALL; default da_DK.UTF-8, as the expected outputs were made with Danish regional settings; a locale the system
# lacks is made in the work folder with localedef, no install needed). -t: a case's
# own time-limit is multiplied by this (default 1), for a machine slower than the owner's PC (a VM). The cases with a
# time-limit of their own (speed tests) run one at a time after the others, as in run-tests.ps1.
# A case's own library (library = <folder>) made for Windows alone (a win-lib and no lin-lib) gets the
# repository's lin-lib; one that tests the platform part has a lin-lib of its own.
#
# Linux's differences (LANGUAGE.md "Linux") are counted apart from failures: an exit code is 8 bits there, and a
# line ends in LF, so an output or file that differs from the expected only in CR LF counts as such. A case can
# say what Linux gives where it differs otherwise: linux-<key> takes the place of <key> (linux-source,
# linux-program-exit, linux-program-output, linux-program-memory-limit, ...; linux-message of all messages), or
# "linux = skip <reason>" leaves it out on Linux. run-tests.ps1 does not read these keys.
# Left out on Linux, and counted: program-console (console-host.exe), program-imports and program-subsystem
# (a Windows program's header), lock-source and lock-library (Linux has no enforced locks), llvm other than system
# (the Linux compiler finds LLVM in /usr/bin only). The never-crash test is not here yet.
# Exit code: 0 when no case failed.
set -u
compiler=''
only=''
jobs=$(nproc)
locale_name='da_DK.UTF-8'
factor=1
while getopts 'c:o:j:l:t:' option; do
  case "$option" in
    t) factor="$OPTARG" ;;
    c) compiler="$OPTARG" ;;
    o) only="$OPTARG" ;;
    j) jobs="$OPTARG" ;;
    l) locale_name="$OPTARG" ;;
    *) echo "usage: $0 -c <ube> [-o <pattern>] [-j <jobs>] [-l <locale>]" >&2; exit 2 ;;
  esac
done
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
# A locale the system does not have (locale writes a warning for it) is made in the work folder from glibc's own
# definitions (localedef: no install, no sudo), and the programs find it there through LOCPATH.
if [ -n "$(LC_ALL="$locale_name" locale 2>&1 >/dev/null)" ]; then
  locale_charset="${locale_name#*.}"
  [ "$locale_charset" = "$locale_name" ] && locale_charset='UTF-8'
  mkdir -p "$work/locale"
  if ! localedef -i "${locale_name%%.*}" -f "$locale_charset" "$work/locale/$locale_name" >/dev/null 2>&1; then
    echo "the locale $locale_name is not on this system and localedef cannot make it" >&2
    exit 2
  fi
  export LOCPATH="$work/locale"
fi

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
  [ "$(get program-console no)" = yes ] && skip='program-console (console-host.exe is Windows)'
  [ -n "${cfg[program-imports]+x}" ] && skip='program-imports (a Windows program header)'
  [ -n "${cfg[program-subsystem]+x}" ] && skip='program-subsystem (a Windows program header)'
  [ "$(get lock-source no)" = yes ] && skip='lock-source (Linux has no enforced locks)'
  [ -n "$(get lock-library '')" ] && skip='lock-library (Linux has no enforced locks)'
  [ "$(get llvm system)" != system ] && skip='llvm (the Linux compiler finds LLVM in /usr/bin only)'
  if [ -n "$skip" ]; then echo "SKIP $name: $skip" > "$result"; return; fi
  # linux-<key> takes the place of <key> (linux-message of every message).
  for key in "${!cfg[@]}"; do
    case "$key" in
      linux-message|linux) ;;
      linux-*) cfg[${key#linux-}]="${cfg[$key]}" ;;
    esac
  done
  if [ "${cfg[linux-message]+x}" = x ]; then messages=("${linux_messages[@]}"); fi
  # The cases' paths are written as on Windows: \ is / here.
  for key in source source-name source-prefix source-head program-output program-input library; do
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
    local repeat i
    repeat="$(get source-prefix-repeat 1)"
    {
      [ -n "${cfg[source-head]+x}" ] && cat "$folder/${cfg[source-head]}"
      if [ "$(get source-prefix-numbered no)" = yes ]; then
        for ((i = 1; i <= repeat; i++)); do sed "s/{n}/$i/g" "$folder/${cfg[source-prefix]}"; done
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
  if [ "$library" != repository ] || [ "$place" != up ]; then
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

  local started finished stdout_file="$dir/ube-compiler-out" stderr_file="$dir/ube-compiler-err" code
  started=$(date +%s%N)
  eval "timeout -s KILL $((limit / 1000 + 1)) \"\$ube\" $arguments" > "$stdout_file" 2> "$stderr_file" < /dev/null
  code=$?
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
        eval "set -- $(get program-arguments '')"
        if [ -n "${cfg[program-memory-limit]+x}" ]; then
          # Address space, not committed memory as on Windows: the limit plus 16 MB for the program's code, libc and
          # the loader (a UBE program starts in about 4 MB; measured 2026-12-16).
          # Its standard input is its program-input, as in run-tests.ps1 (since 0.0.225; /dev/null without one).
          ulimit -v $(( (${cfg[program-memory-limit]} + 16) * 1024 ))
          timeout -s KILL 10 "$output" "$@" < "$input" > /dev/null 2>&1
          echo $? > "$dir/ube-program-exit"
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
          timeout -s KILL 10 "$output" "$@" < "$input" > "$out" 2>/dev/null
          echo $? > "$dir/ube-program-exit"
        fi
      )
      t1=$(date +%s%N)
      program_code="$(cat "$dir/ube-program-exit")"
      local want_exit=$(( ${cfg[program-exit]} & 255 ))
      if [ $(( (t1 - t0) / 1000000 )) -ge 9900 ]; then
        reasons+=('the made program was stopped after 10 s')
      elif [ "$program_code" -ne "${cfg[program-exit]}" ]; then
        if [ "$program_code" -eq "$want_exit" ]; then notes+=(exit); else reasons+=("the made program's exit code is $program_code, expected ${cfg[program-exit]}"); fi
      fi
      if [ -n "${cfg[program-size-max]+x}" ]; then
        local size; size=$(stat -c %s "$output")
        [ "$size" -gt "${cfg[program-size-max]}" ] && reasons+=("the made program has $size bytes, at most ${cfg[program-size-max]} expected")
      fi
      if [ -n "${cfg[program-memory-limit]+x}" ]; then
        :
      elif [ -n "${cfg[program-output]+x}" ]; then
        if ! cmp -s "$out" "$folder/${cfg[program-output]}"; then
          if cmp -s "$out" <(sed 's/\r$//' "$folder/${cfg[program-output]}"); then notes+=(lf); else reasons+=("the made program's output differs: '$(head -c 400 "$out")'"); fi
        fi
      elif [ -n "${cfg[program-output-length]+x}" ]; then
        local length; length=$(stat -c %s "$out")
        [ "$length" -ne "${cfg[program-output-length]}" ] && reasons+=("the made program wrote $length bytes, expected ${cfg[program-output-length]}")
      elif [ -s "$out" ]; then
        reasons+=("the made program wrote output: '$(head -c 300 "$out")'")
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
    { printf 'FAIL %s:' "$name"; printf ' %s |' "${reasons[@]}"; echo; } > "$result"
  elif [ "${#notes[@]}" -gt 0 ]; then
    echo "LINUX $name: $(printf '%s\n' "${notes[@]}" | sort -u | tr '\n' ' ')" > "$result"
  else
    echo "PASS $name $ms" > "$result"
  fi
  rm -rf "$dir"
}
export -f run_case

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
xargs -a "$work/list-timed" -P 1 -I{} bash -c 'run_case "$1"' _ {}
total=$(wc -l < "$work/list")
passed=$(cat "$work/results"/* 2>/dev/null | grep -c '^PASS')
linux=$(cat "$work/results"/* 2>/dev/null | grep -c '^LINUX')
skipped=$(cat "$work/results"/* 2>/dev/null | grep -c '^SKIP')
failed=$(( total - passed - linux - skipped ))
cat "$work/results"/* 2>/dev/null | grep '^FAIL' | sort
for name in $(cat "$work/list"); do [ -f "$work/results/$name" ] || echo "FAIL $name: no result (the script stopped in it)"; done
echo "$passed of $total cases passed; $linux differ only as Linux does; $skipped left out on Linux; $failed failed. $(( $(date +%s) - started )) s."
echo "Results: $work/results"
[ "$failed" -eq 0 ]
