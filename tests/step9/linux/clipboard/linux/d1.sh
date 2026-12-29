# one program: the label to the label, the picture to the picture
rm -f a.txt; (timeout 12 ./D1 a.txt 50 60 all x keep > a.err 2>&1 &); sleep 1.5; python3 shot.py d1-0.png
./xt "m 90 120; w 100; d 1; w 200; m 110 120; w 150; m 160 125; w 200; m 200 125; w 300"; python3 shot.py d1-1.png; ./xt "u 1; w 300"
./xt "m 90 200; w 100; d 1; w 150; m 100 205; w 150; m 200 205; w 300"; python3 shot.py d1-2.png; ./xt "u 1; w 300"; python3 shot.py d1-3.png
sleep 1; cat a.txt a.err
