# fake.py mode socket-path : stands between a program and CUPS and answers badly in some way
import socket,sys,os,time,threading
mode,path=sys.argv[1:3]
if os.path.exists(path): os.unlink(path)
s=socket.socket(socket.AF_UNIX); s.bind(path); s.listen(9)
def real(req):
    c=socket.socket(socket.AF_UNIX); c.connect('/run/cups/cups.sock'); c.sendall(req); r=b''
    while True:
        d=c.recv(65536)
        if not d: return r
        r+=d
def serve(c):
    b=b''
    while b'\r\n\r\n' not in b: b+=c.recv(65536)
    h,body=b.split(b'\r\n\r\n',1); n=[int(l.split(b':')[1]) for l in h.split(b'\r\n') if l.lower().startswith(b'content-length')][0]
    if mode=='hang': time.sleep(60); return
    while len(body)<n: body+=c.recv(65536)
    if mode=='close': c.close(); return
    if mode=='junk': c.sendall(b'hello world\r\n\r\nno\r\n'); c.close(); return
    if mode=='auth':
        a=[l for l in h.split(b'\r\n') if l.startswith(b'Authorization')]
        print(a,flush=True)
        if not a: c.sendall(b'HTTP/1.1 401 Unauthorized\r\nWWW-Authenticate: Basic realm="CUPS", PeerCred\r\nContent-Length: 0\r\n\r\n'); c.close(); return
        b=b'\r\n'.join(l for l in h.split(b'\r\n') if not l.startswith(b'Authorization'))+b'\r\n\r\n'+body
    else: b=h+b'\r\n\r\n'+body
    r=real(b); rh,rb=r.split(b'\r\n\r\n',1)
    if b'chunked' in rh.lower():
        o=b''
        while rb:
            l,rb=rb.split(b'\r\n',1); k=int(l,16)
            if k==0: break
            o+=rb[:k]; rb=rb[k+2:]
        rb=o
    if mode=='cut': c.sendall(b'HTTP/1.1 200 OK\r\nContent-Length: %d\r\n\r\n'%len(rb)+rb[:len(rb)//2])
    elif mode=='chunks':
        c.sendall(b'HTTP/1.1 100 Continue\r\n\r\nHTTP/1.1 200 OK\r\nTransfer-Encoding: chunked\r\n\r\n')
        for i in range(0,len(rb),777): p=rb[i:i+777]; c.sendall(b'%x;a=b\r\n'%len(p)+p[:300]); time.sleep(0.001); c.sendall(p[300:]+b'\r\n')
        c.sendall(b'0\r\n\r\n')
    else: c.sendall(b'HTTP/1.1 200 OK\r\nContent-Length: %d\r\n\r\n'%len(rb)+rb)
    c.close()
while True:
    c,_=s.accept(); threading.Thread(target=serve,args=(c,),daemon=True).start()
