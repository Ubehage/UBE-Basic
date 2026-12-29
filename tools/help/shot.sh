#!/bin/sh
# shot.sh name path[#anchor] [width] [height] [root]: a screenshot of a help page in its frame, in temp/helpwork/shots/name.png
R=$(cd "$(dirname "$0")/../.." && pwd -W); D="$R/temp/helpwork"
timeout 60 "/c/Program Files/Google/Chrome/Application/chrome.exe" --headless=new --disable-gpu --no-first-run --hide-scrollbars \
 --user-data-dir="$D/chrome-$1" --allow-file-access-from-files --window-size=${3:-1300},${4:-900} --virtual-time-budget=4000 \
 --screenshot="$D/shots/$1.png" "file:///${5:-$R/help}/index.html#$2" 2>&1 | tail -1
rm -rf "$D/chrome-$1"
