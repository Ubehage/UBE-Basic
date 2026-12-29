echo "== own text -> partner"; (timeout 9 ./C1 set aé€_b 4000 &); sleep 0.7
python3 partner.py ask TARGETS UTF8_STRING STRING TEXT "text/plain;charset=utf-8" TIMESTAMP text/rtf; python3 partner.py multi UTF8_STRING image/png STRING; python3 gtkclip.py get; sleep 4
echo "== picture -> partner"; (timeout 9 ./C1 setpic rgb24.bmp 5000 &); sleep 0.7
python3 partner.py ask TARGETS image/png -o p.png; python3 partner.py ask image/bmp -o p.bmp; python3 gtkclip.py pic g.png; file rgb24.bmp p.png p.bmp g.png
python3 -c "
from PIL import Image
a=[Image.open(f).convert('RGB') for f in ('rgb24.bmp','p.png','p.bmp','g.png')]
print([i.size for i in a],[a[0].tobytes()==i.tobytes() for i in a])"; timeout 5 ./C1 formats; timeout 5 ./C1 getpic back.bmp; cmp back.bmp p.bmp && echo same; sleep 4
echo "== partner -> C1"
for k in "text:a
b" old refuse silent incr:25000000 die:3 stall:3; do echo "-- $k"; (timeout 12 python3 partner.py own "$k" 8 &); sleep 0.5; timeout 9 ./C1 formats; if [ "${k%%:*}" = incr ]; then timeout 9 ./C1 len; else timeout 9 ./C1 get; fi; timeout 3 ./C1 set x; sleep 0.3; done
echo "== gtk -> C1"; (timeout 9 python3 gtkclip.py setpic p.png 3 &) ; sleep 1.2; timeout 5 ./C1 formats; timeout 5 ./C1 getpic back2.bmp; python3 -c "
from PIL import Image
print(Image.open('back2.bmp').convert('RGB').tobytes()==Image.open('rgb24.bmp').convert('RGB').tobytes())"; sleep 2.5
(timeout 9 python3 gtkclip.py settext 'l1\nl2\r\nl3\u00e9' 3 &) ; sleep 1.2;  timeout 5 ./C1 get
