# two programs: name, what, feed, over, steps while held, end
go() { echo "=== $1"; rm -f a.txt b.txt; timeout 25 ./D1 a.txt 50 60 $2 $3 x > a.err 2>&1 & A=$!; timeout 25 ./D1 b.txt 500 60 x x $4 > b.err 2>&1 & B=$!; sleep 1.6
./xt "m 90 120; w 100; d 1; w 150; m 100 121; w 100; m 420 300; w 200; m 640 125; w 250; $5"; python3 shot.py d2-$1.png 400 40 400 200; ./xt "$6; w ${7:-400}"; [ -n "$8" ] && sleep $8
echo "-- source"; cat a.txt a.err; echo "-- target"; cat b.txt b.err; kill $A $B 2>/dev/null; wait $A $B 2>/dev/null; }
go all all x keep "" "u 1"
go promise promise x move "" "u 1"
go ctrl text x keep "K 37; w 250" "u 1; w 100; L 37"
go none text x none "" "u 1"
go scroll text x scroll "" "u 1"
go esc text x keep "" "k 9; w 200; u 1"
go right text x keep "" "d 3; w 200; u 3; u 1"
go link link own keep "K 37; K 50; w 250" "u 1; w 100; L 37; L 50"
go big big x x "" "u 1" 3000
