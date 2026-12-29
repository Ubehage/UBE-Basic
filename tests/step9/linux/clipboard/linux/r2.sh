echo "== picture"; (timeout 9 ./C1 setpic rgb24.bmp 4000 &); sleep 0.7
python3 partner.py ask image/png -o p.png; python3 gtkclip.py pic g.png
python3 -c "
from PIL import Image
a=[Image.open(f).convert('RGB') for f in ('rgb24.bmp','p.png','g.png')]
print([a[0].tobytes()==i.tobytes() for i in a])"; sleep 4
(timeout 9 python3 gtkclip.py setpic p.png 3 &) ; sleep 1.2; timeout 5 ./C1 formats; timeout 5 ./C1 getpic back2.bmp; python3 -c "
from PIL import Image
print('from gtk',Image.open('back2.bmp').convert('RGB').tobytes()==Image.open('rgb24.bmp').convert('RGB').tobytes())"; sleep 2.5
echo "== refusing"; (timeout 9 python3 partner.py own refuse 3 &); sleep 0.6; timeout 9 ./C1 formats; sleep 3; timeout 5 ./C1 formats
echo "== silent";  (timeout 9 python3 partner.py own silent 4 &); sleep 0.6; timeout 9 ./C1 get; sleep 4
echo "== big own"; (timeout 20 ./C1 big 30000000 9000 &); sleep 1; python3 partner.py ask UTF8_STRING STRING; timeout 9 ./C1 len; for i in 1 2 3; do python3 partner.py askdie UTF8_STRING; done; python3 partner.py ask UTF8_STRING & python3 partner.py ask UTF8_STRING & python3 partner.py multi UTF8_STRING STRING; wait; ps -o rss,cmd -C C1; python3 gtkclip.py get; sleep 6
echo "== busy"; (timeout 9 ./C2 busy 3000 &); sleep 0.5; timeout 5 ./C1 get; python3 partner.py ask UTF8_STRING; sleep 3
echo "== waits"; (sleep 2; echo typed) | timeout 9 ./C2 line & sleep 0.7; timeout 5 ./C1 get; wait
echo "== many"; timeout 60 ./C2 many 3000; timeout 60 ./C2 threads 3000
echo "== two programs write and read"; timeout 60 ./C2 threads 500 & timeout 60 ./C2 threads 500; wait
