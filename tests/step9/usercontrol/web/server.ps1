# The server that Web.ube asks (Windows). Usage: server.ps1 port
param([int]$port)
$l = [Net.Sockets.TcpListener]::new([Net.IPAddress]::Loopback, $port); $l.Start()
$work = {
    param($c, $me)
    $s = $c.GetStream(); $r = [IO.StreamReader]::new($s, [Text.Encoding]::ASCII)
    $path = $r.ReadLine().Split(' ')[1]
    while ($r.ReadLine()) { }
    function send($t) { $b = [Text.Encoding]::ASCII.GetBytes($t); $s.Write($b, 0, $b.Length); $s.Flush() }
    $ok = "HTTP/1.1 200 OK`r`nConnection: close`r`nContent-Type: text/plain; charset=utf-8`r`n"
    try {
        if ($path -eq '/hello') { send ($ok + "Content-Length: 12`r`n`r`nhello, world") }
        elseif ($path -eq '/empty') { send ($ok + "Content-Length: 0`r`n`r`n") }
        elseif ($path -eq '/chunked') { send ($ok + "Transfer-Encoding: chunked`r`n`r`n")
            foreach ($t in 'one ', 'two and ', 'three') { send (('{0:x};a=b' -f $t.Length) + "`r`n$t`r`n"); Start-Sleep -Milliseconds 50 }
            send "0`r`n`r`n" }
        elseif ($path -eq '/big') { send ($ok + "Content-Length: 5000000`r`n`r`n"); $b = [byte[]]::new(100000)
            for ($i = 0; $i -lt 100000; $i++) { $b[$i] = $i % 250 }
            for ($i = 0; $i -lt 50; $i++) { $s.Write($b, 0, 100000); Start-Sleep -Milliseconds 10 } }
        elseif ($path -eq '/slow') { send ($ok + "Content-Length: 5000000`r`n`r`n"); for ($i = 0; $i -lt 300; $i++) { send ('x' * 100); Start-Sleep -Milliseconds 50 } }
        elseif ($path -eq '/a/moved') { send "HTTP/1.1 302 Found`r`nConnection: close`r`nLocation: ../hello`r`nContent-Length: 0`r`n`r`n" }
        elseif ($path -eq '/cut') { send ($ok + "Content-Length: 1000`r`n`r`nonly this") }
        elseif ($path -eq '/open') { send ($ok + "`r`nuntil the end") }
        elseif ($path.StartsWith('/echo')) { send ($ok + "Content-Length: $($path.Length)`r`n`r`n$path") }
        elseif ($path -eq '/quit') { send ($ok + "Content-Length: 3`r`n`r`nbye"); $c.Close(); Stop-Process -Id $me }
        else { send "HTTP/1.1 404 Not Found`r`nConnection: close`r`nContent-Length: 4`r`n`r`nnone" }
    } catch { }
    $c.Close()
}
$pool = [RunspaceFactory]::CreateRunspacePool(1, 20); $pool.Open()
while ($true) {
    $c = $l.AcceptTcpClient(); $p = [PowerShell]::Create(); $p.RunspacePool = $pool
    [void]$p.AddScript($work).AddArgument($c).AddArgument($PID).BeginInvoke()
}
