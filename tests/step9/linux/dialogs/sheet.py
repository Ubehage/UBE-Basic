# sheet.py out.png width cases.txt : each line "command | keys for ./xt | secs before the picture"; the pictures of all on one sheet, the outputs printed
import subprocess,sys,time
from PIL import Image,ImageDraw
shots=[]
for n,l in enumerate(open(sys.argv[3])):
    if not l.strip(): continue
    p=[x.strip() for x in l.split('|')]+['','']
    f=open('o.txt','w'); q=subprocess.Popen('exec '+p[0],shell=True,stdout=f,stderr=f,stdin=subprocess.DEVNULL)
    time.sleep(float(p[2] or 0.8)); subprocess.run(['python3','shot.py','t.png']); im=Image.open('t.png').convert('RGB')
    if p[1]: subprocess.run(['./xt',p[1]])
    try: q.wait(4); e='rc %d'%q.returncode
    except subprocess.TimeoutExpired: q.kill(); q.wait(); e='STILL OPEN, killed'
    print(n,p[0],'|',p[1],'->',open('o.txt').read()[:300].strip().replace('\n',' / '),e)
    b=im.getbbox()
    if b: shots.append((n,im.crop(b)))
W=int(sys.argv[2]); x=y=h=0; at=[]
for n,i in shots:
    if x+i.width>W: x=0; y+=h+18; h=0
    at.append((x,y,n,i)); x+=i.width+8; h=max(h,i.height)
s=Image.new('RGB',(W,max(y+h+18,20)),(90,120,90)); d=ImageDraw.Draw(s)
for x,y,n,i in at: d.text((x+2,y+2),str(n),fill=(255,255,255)); s.paste(i,(x,y+16))
s.save(sys.argv[1])
