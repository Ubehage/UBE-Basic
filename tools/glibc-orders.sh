#!/bin/bash
# glibc-orders.sh: measures glibc's order of the items tools/make-locale-names.ps1 -WriteItems wrote, in every glibc
# locale it lists, so that make-locale-names.ps1 -GlibcOrders can choose each Windows culture's stand-in from what
# glibc really does (0.0.296). Run it on Linux, with glibc's locale sources (/usr/share/i18n/locales) and localedef:
#   bash tools/glibc-orders.sh <folder holding items.tsv and locales.txt>
# It installs nothing: each locale is built with localedef into <folder>/built (LOCPATH, for this script only). Then
# it sorts items.tsv (each transformed item, a tab, its number) by each locale with sort, which compares by strcoll:
# glibc's same collation tables as wcscoll_l, which UBE's StrComp uses. It writes <folder>/orders/<locale>.txt: the
# items' numbers in the locale's order, one a line, "=" before one that glibc calls equal to the one before it (sort -s
# keeps equal items in their order, and sort -s -u gives the first of each run of equal ones). Identical orders are kept
# once: orders/same.txt lists "<locale> <locale whose file it is>". orders/items.md5 is the MD5 of the items.tsv sorted,
# which make-locale-names.ps1 -GlibcOrders checks against its own items (since the fifth fix round of 0.0.296, when the
# items grew by the kana, the Hangul letters and the cultures' everyday letters). Last, <folder>/glibc-orders.tar.gz
# holds orders/. A locale localedef cannot build is listed in orders/failed.txt. About 3 to 4 minutes with 4 processors
# on Mint for 326 locales (150 s for 11482 items in the fourth fix round).
set -u
folder="$(cd "${1:?give the folder holding items.tsv and locales.txt}" && pwd)"
[ -f "$folder/items.tsv" ] && [ -f "$folder/locales.txt" ] || { echo "No items.tsv and locales.txt in $folder" >&2; exit 1; }
built="$folder/built"
orders="$folder/orders"
work="$folder/work"
rm -rf "$orders" "$work"
mkdir -p "$built" "$orders" "$work"
md5sum < "$folder/items.tsv" | cut -d' ' -f1 > "$orders/items.md5"
jobs="$(nproc 2>/dev/null || echo 2)"
echo "glibc: $(ldd --version 2>&1 | head -n 1); $(wc -l < "$folder/items.tsv") items; $jobs at once"

# glibc's name of a locale source: "sr_RS@latin" is sr_RS.UTF-8@latin, "eo" eo.UTF-8.
name_of() {
  case "$1" in
    *@*) printf '%s.UTF-8@%s' "${1%%@*}" "${1#*@}" ;;
    *) printf '%s.UTF-8' "$1" ;;
  esac
}

# Builds one locale (a source's name) into $built, unless it is there already; then sorts the items by it.
measure_one() {
  local source="$1" name
  name="$(name_of "$source")"
  if [ ! -f "$built/$name/LC_COLLATE" ]; then
    localedef -c -i "$source" -f UTF-8 "$built/$name" > "$work/$name.localedef" 2>&1
  fi
  # The locale must really be in use: with a name glibc cannot load, sort would quietly compare as "C".
  if [ "$(LOCPATH="$built" LC_ALL="$name" locale charmap 2>&1)" != "UTF-8" ]; then
    echo "$name" >> "$work/failed.$source"
    return 0
  fi
  LOCPATH="$built" LC_ALL="$name" sort -s -t "$(printf '\t')" -k1,1 "$folder/items.tsv" | cut -f2 > "$work/$name.all"
  LOCPATH="$built" LC_ALL="$name" sort -s -u -t "$(printf '\t')" -k1,1 "$folder/items.tsv" | cut -f2 > "$work/$name.first"
  awk 'NR == FNR { first[$1] = 1; next } { if ((FNR > 1) && !($1 in first)) printf "="; print $1 }' \
    "$work/$name.first" "$work/$name.all" > "$orders/$name.txt"
  rm -f "$work/$name.all" "$work/$name.first"
}
export -f name_of measure_one
export built orders work folder

start=$SECONDS
tr -d '\r' < "$folder/locales.txt" | grep -v '^$' | xargs -P "$jobs" -I{} bash -c 'measure_one "$1"' _ {}
cat "$work"/failed.* > "$orders/failed.txt" 2>/dev/null || : > "$orders/failed.txt"
echo "$(ls "$orders" | grep -c '\.txt$') files, $(wc -l < "$orders/failed.txt") locales failed, in $((SECONDS - start)) s"

# Identical orders once.
: > "$orders/same.txt"
declare -A kept
for file in "$orders"/*.txt; do
  base="$(basename "$file" .txt)"
  case "$base" in same|failed) continue ;; esac
  sum="$(md5sum < "$file" | cut -d' ' -f1)"
  if [ -n "${kept[$sum]:-}" ]; then
    echo "$base ${kept[$sum]}" >> "$orders/same.txt"
    rm -f "$file"
  else
    kept[$sum]="$base"
  fi
done
echo "$(ls "$orders" | grep -c '\.txt$') files after keeping identical orders once"
tar -czf "$folder/glibc-orders.tar.gz" -C "$folder" orders
echo "Wrote $folder/glibc-orders.tar.gz ($(stat -c %s "$folder/glibc-orders.tar.gz") bytes)"
