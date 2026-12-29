# a printer on port 9100: each connection is a file in /tmp/print/jobs
import socket,os,sys,threading
d='/tmp/print/jobs'; os.makedirs(d,exist_ok=True)
port=int(sys.argv[1]); s=socket.socket(); s.setsockopt(socket.SOL_SOCKET,socket.SO_REUSEADDR,1); s.bind(('127.0.0.1',port)); s.listen(9); n=0
while 1:
    c,_=s.accept(); b=b''
    while 1:
        x=c.recv(65536)
        if not x: break
        b+=x
    n+=1
    open('%s/%d-%03d.part'%(d,port,n),'wb').write(b); os.rename('%s/%d-%03d.part'%(d,port,n),'%s/%d-%03d.pdf'%(d,port,n)); c.close()
