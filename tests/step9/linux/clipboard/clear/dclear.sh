# in /tmp/clip, with D1clear (D1.ube), xt, shot.py and ../../../clipboard/clear/soft.png: a picture with clear parts dragged to GTK (given, promised) and from GTK
ends() { echo "-- ube"; grep -vE "^ ?(feed|over)" a.txt; cat a.err; echo "-- gtk"; grep -v Warning g.txt; kill $A $G 2>/dev/null; wait $A $G 2>/dev/null; }
begins() { echo "=== $1"; rm -f a.txt g.txt got.png on*.bmp; timeout 30 ./D1clear a.txt 50 60 $2 $3 $4 > a.err 2>&1 & A=$!; timeout 30 python3 gtkclear.py 500 60 $5 > g.txt 2>&1 & G=$!; sleep 2.2; }
out="m 90 120; w 100; d 1; w 150; m 100 121; w 100; m 420 300; w 200; m 720 180; w 200; m 725 182; w 250"
in="m 560 180; w 100; d 1; w 150; m 570 181; w 60; m 600 185; w 100; m 420 300; w 200; m 200 125; w 200; m 205 126; w 250"
begins "clear, to gtk" all x x; ./xt "$out; u 1; w 600"; ends; python3 cmpc.py gtk
begins "clear, promised, to gtk" promise x x; ./xt "$out; u 1; w 600"; ends; python3 cmpc.py gtk
begins "clear, from gtk" x x x; ./xt "$in; u 1; w 700"; python3 shot.py $1 0 0 900 400; ends; python3 cmpc.py ube
