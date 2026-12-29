# bigpic.py FILE WIDTH HEIGHT : a bitmap file with noise-free but varied pixels
import sys
from PIL import Image
w,h=int(sys.argv[2]),int(sys.argv[3]); r=bytes((x*7+x//256*13)&255 for x in range(w*3+h*3))
Image.frombytes("RGB",(w,h),b"".join(r[y*3:y*3+w*3] for y in range(h))).save(sys.argv[1])
