echo "== without a manager"; time timeout 9 ./C3 none; timeout 5 ./C1 get
echo "== big picture"; python3 keep_bigpic.py big.bmp 4000 2500; ls -l big.bmp; (timeout 25 ./C1 setpic big.bmp 12000 &); sleep 2; python3 partner.py ask image/bmp; python3 partner.py ask image/png -o big.png; timeout 20 ./C1 getpic back.bmp
python3 -c "
from PIL import Image
Image.MAX_IMAGE_PIXELS=None
print([Image.open(f).convert('RGB').tobytes()==Image.open('big.bmp').tobytes() for f in ('big.png','back.bmp')])"
sleep 9
echo "== with csd-clipboard"
setsid dbus-run-session -- /usr/bin/csd-clipboard > csd.log 2>&1 < /dev/null & M=$!; sleep 2; pgrep -af csd-clip
for k in none end error reader rich big; do s=$(date +%s%N); timeout 20 ./C3 $k; echo "$k rc $? $(( ($(date +%s%N)-s)/1000000 )) ms"; if [ $k = big ]; then timeout 9 ./C1 len; else timeout 5 ./C1 get; fi; done
timeout 20 ./C3 rich; timeout 5 ./C1 formats; timeout 5 ./C1 rtf; timeout 5 ./C1 getpic kept.bmp; cmp kept.bmp p.bmp && echo same
kill -- -$M 2>/dev/null || kill $M; sleep 1; pgrep -af csd-clip
echo "== the server goes"
Xephyr :41 -screen 300x200 -ac >/dev/null 2>&1 & X=$!; sleep 1.5; (sleep 1.1; kill $X) & DISPLAY=:41 timeout 20 ./C3 lost | sed -n '1,9p;$p'
