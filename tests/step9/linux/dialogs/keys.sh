rm -f said.txt; g='m 155 146; d 1; u 1; w 1500'
for c in keys keys2; do echo "== $c"; ./F2 $c >f.txt 2>&1 </dev/null & P=$!; sleep 1; ./xt "$g"; python3 shot.py f_$c.png 0 0 1200 600; wmctrl -c "Owner form"; sleep 0.5; pkill -x F2; cat said.txt f.txt; rm said.txt; done
echo "== other programs"; echo > a1.txt; xed a1.txt 2>/dev/null & X=$!; zenity --entry --title="Zen entry" --text=hello >z.txt 2>/dev/null & Z=$!; sleep 4; wmctrl -lp
./K1 "A=a1.txt/Z=300/S=Hello from UBE{ENTER}+abc^x {TAB}x{ENTER}/U=/Z=2500"; python3 shot.py f_xed.png
./K1 "A=zen e/W=+zenity %{F10}{BS 0}!/Z=300"; python3 shot.py f_zen.png; ./K1 "A=ENTRY/S=~/Z=500"; cat z.txt
xset q | grep Caps; ./xt "k 66"; xset q | grep Caps; ./K1 "A=a1.txt/S={ENTER}caps On/Z=300"; xset q | grep Caps; ./xt "k 66"
./K1 "A=no such/N=/E=/P=1/P=$X/S=a{NOKEY}/S=(ab/S=a}/S={a/S={LEFT -1}/S={h 5} ^{A 2}/Z=300"; python3 shot.py f_xed2.png
setxkbmap -query; xmodmap -pke 2>/dev/null | grep -c "keycode.*= [a-zA-Z0-9]"
kill $X $Z
