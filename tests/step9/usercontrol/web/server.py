# The server that Web.ube asks (Linux). Usage: server.py port [certificate key]
import socket, ssl, sys, threading, time
port = int(sys.argv[1])
def answer(c):
    try:
        if len(sys.argv) > 2:
            x = ssl.SSLContext(ssl.PROTOCOL_TLS_SERVER); x.load_cert_chain(sys.argv[2], sys.argv[3]); c = x.wrap_socket(c, server_side=True)
        head = b''
        while b'\r\n\r\n' not in head:
            d = c.recv(4096)
            if not d: return
            head += d
        path = head.split(b' ')[1].decode()
        def send(t): c.sendall(t if isinstance(t, bytes) else t.encode())
        ok = 'HTTP/1.1 200 OK\r\nContent-Type: text/plain; charset=utf-8\r\n'
        if path == '/hello': send(ok + 'Content-Length: 12\r\n\r\nhello, world')
        elif path == '/empty': send(ok + 'Content-Length: 0\r\n\r\n')
        elif path == '/chunked':
            send(ok + 'Transfer-Encoding: chunked\r\n\r\n')
            for t in ('one ', 'two and ', 'three'): send('%x;a=b\r\n%s\r\n' % (len(t), t)); time.sleep(0.05)
            send('0\r\n\r\n')
        elif path == '/big':
            send(ok + 'Content-Length: 5000000\r\n\r\n'); b = bytes(range(250)) * 400
            for i in range(50): send(b); time.sleep(0.01)
        elif path == '/slow':
            send(ok + 'Content-Length: 5000000\r\n\r\n')
            for i in range(300): send(b'x' * 100); time.sleep(0.05)
        elif path == '/a/moved': send('HTTP/1.1 302 Found\r\nLocation: ../hello\r\nContent-Length: 0\r\n\r\n')
        elif path == '/cut': send(ok + 'Content-Length: 1000\r\n\r\nonly this')
        elif path == '/open': send(ok + '\r\nuntil the end')
        elif path.startswith('/echo'): send(ok + 'Content-Length: %d\r\n\r\n%s' % (len(path), path))
        elif path == '/quit': import os; send(ok + 'Content-Length: 3\r\n\r\nbye'); c.close(); os._exit(0)
        else: send('HTTP/1.1 404 Not Found\r\nContent-Length: 4\r\n\r\nnone')
        c.close()
    except Exception as e: print(path if 'path' in dir() else '', e)
s = socket.socket(); s.setsockopt(socket.SOL_SOCKET, socket.SO_REUSEADDR, 1); s.bind(('127.0.0.1', port)); s.listen(20)
while True:
    c, a = s.accept()
    threading.Thread(target=answer, args=(c,), daemon=True).start()
