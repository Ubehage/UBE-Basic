ends() { echo "-- ube"; cat a.txt a.err; echo "-- gtk"; grep -v Warning g.txt; kill $A $G 2>/dev/null; wait $A $G 2>/dev/null; }
begins() { echo "=== $1"; rm -f a.txt g.txt; timeout 30 ./D1 a.txt 50 60 $2 $3 $4 > a.err 2>&1 & A=$!; timeout 30 python3 gtkdnd.py 500 60 $5 > g.txt 2>&1 & G=$!; sleep 2.2; }
out="m 90 120; w 100; d 1; w 150; m 100 121; w 100; m 420 300; w 200; m 720 180; w 200; m 725 182; w 250"
in="m 560 180; w 100; d 1; w 150; m 570 181; w 60; m 600 185; w 100; m 420 300; w 200; m 200 125; w 200; m 205 126; w 250"
begins "to gtk" all x x; ./xt "$out"; python3 shot.py d3-1.png 0 0 900 400; ./xt "u 1; w 500"; ends
begins "to gtk, promised, copy only by Ctrl" promise x x; ./xt "$out; K 37; w 100; m 730 183; w 200; u 1; w 100; L 37; w 500"; ends
begins "to gtk, big" big x x; ./xt "$out; u 1; w 3000"; ends
begins "from gtk" x x x; ./xt "$in"; python3 shot.py d3-2.png 0 0 900 400; ./xt "u 1; w 500"; ends
begins "from gtk, moved" x x move; ./xt "$in; u 1; w 500"; ends
begins "from gtk to the picture" x x x; ./xt "m 560 180; w 100; d 1; w 150; m 570 181; w 60; m 600 185; w 100; m 420 300; w 200; m 200 205; w 200; m 205 206; w 250; u 1; w 500"; ends
begins "gtk goes while it drags" x x x die-drag; ./xt "$in; u 1; w 500"; ./xt "m 90 120; w 100; d 1; w 150; m 200 125; w 200; u 1; w 300"; ends
begins "gtk goes at the drop" all x x die-drop; ./xt "$out; u 1; w 1000"; ends
