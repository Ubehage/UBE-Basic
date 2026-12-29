Set-Location C:\ubetest\si
Start-Transcript C:\ubetest\si\netlog.txt -Force
netsh interface ip set address "Ethernet" static 10.77.0.2 255.255.255.0 10.77.0.1
$p = Start-Process .\SysInfoLive.exe '40' -PassThru -RedirectStandardOutput C:\ubetest\si\net.txt
1..18 | % { "$(Get-Date -Format HH:mm:ss) $((Get-NetAdapter Ethernet).Status) | $((Get-NetRoute -DestinationPrefix 0.0.0.0/0 -ErrorAction SilentlyContinue | % { $_.NextHop + ' ' + $_.State }) -join ',') | $((Get-NetIPAddress -InterfaceAlias Ethernet -AddressFamily IPv4 -ErrorAction SilentlyContinue | % { $_.IPAddress + ' ' + $_.AddressState }) -join ',')"; Start-Sleep 1 }
$p.WaitForExit(60000)
netsh interface ip set address "Ethernet" dhcp
Stop-Transcript
