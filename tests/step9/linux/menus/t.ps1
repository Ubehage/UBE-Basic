# t.ps1 seconds program args : with a time limit, ends only the program it started
$n=[int]$args[0]; $p=Start-Process -FilePath ("U:\menus\"+$args[1]) -ArgumentList ($args[2..99] -join ' ') -WorkingDirectory U:\menus -NoNewWindow -PassThru
if(-not $p.WaitForExit($n*1000)){ $p.Kill(); "time over after $n s: ended $($p.Id)" }
