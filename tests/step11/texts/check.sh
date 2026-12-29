# The compiler's option -texts: a form's .frx that is read from another file (the IDE compiles forms that are not saved with it).
# bash check.sh <compiler> ; run it in this folder. Expects "3 good, 0 wrong".
ube=$1; good=0; wrong=0; out=${TMPDIR:-/tmp}/pieces-$$
say() { if [ "$1" = 0 ]; then good=$((good+1)); else wrong=$((wrong+1)); echo "WRONG: $2"; fi; }
here=$(cygpath -w "$PWD" 2>/dev/null || pwd); s=/; case $here in [A-Z]:*) s=\\;; esac; mkdir -p "$out"; dir=$(cygpath -m "$out" 2>/dev/null || echo "$out")
"$ube" "${here}${s}Pieces.ube" "$dir/Pieces.exe" > "$out/a.txt" 2>&1 </dev/null
grep -q "FPieces.frx is missing" "$out/a.txt"; say $? "the missing file is not reported: $(head -3 "$out/a.txt")"
printf '%s\t%s\tbytes\n' "${here}${s}FPieces.frx" "${here}${s}other.bin" > "$out/list.txt"
"$ube" "${here}${s}Pieces.ube" "$dir/Pieces.exe" -texts "$dir/list.txt" > "$out/b.txt" 2>&1 </dev/null
say $? "it does not compile with the other file: $(head -3 "$out/b.txt")"
tr -d '\0' < "$out/Pieces.exe" | grep -qa "Kirsebar"; say $? "the program does not have the lines of the other file"
rm -r "$out"
echo "$good good, $wrong wrong"
