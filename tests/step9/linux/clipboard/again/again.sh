# in /tmp/clip, with Again, xt and shot.py (../linux): one press and drop, then a second drag that ends with the next click.
# Expected in the target: [text 1] error 0, [text 2] error 0
rm -f a.txt b.txt; ./Again a.txt 50 & A=$!; ./Again b.txt 500 target & B=$!; sleep 2
./xt "m 150 150; w 100; d 1; w 100; m 170 155; w 50; m 420 300; w 100; m 640 150; w 200; u 1; w 700; m 645 155; w 200; d 1; w 100; u 1; w 700"; python3 shot.py again.png 0 0 900 400
echo "-- source"; cat a.txt; echo "-- target"; cat b.txt; kill $A $B; wait $A $B 2>/dev/null
