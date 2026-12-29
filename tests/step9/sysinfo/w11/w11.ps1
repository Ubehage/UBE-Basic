# Changes real things of Windows, one after the other, while SysInfoLive.exe (in the same folder) writes its events.
# Only for a virtual machine, on its desktop, as administrator:  powershell -ExecutionPolicy Bypass -File w11.ps1
# Each line "-- ..." says what is done and, in brackets, the events that must follow it.
if ((Get-CimInstance Win32_ComputerSystem).Model -ne 'VirtualBox') { Write-Output 'only in the virtual machine'; exit 1 }
Set-Location $PSScriptRoot
Add-Type -Namespace U -Name W -MemberDefinition @'
[DllImport("user32.dll", CharSet=CharSet.Unicode)] public static extern IntPtr SendMessageTimeoutW(IntPtr h, uint m, IntPtr w, string l, uint f, uint t, out IntPtr r);
[DllImport("user32.dll")] public static extern IntPtr PostMessageW(IntPtr h, uint m, IntPtr w, IntPtr l);
[DllImport("user32.dll")] public static extern bool SystemParametersInfoW(uint a, uint n, IntPtr p, uint f);
[DllImport("user32.dll")] public static extern bool SetSysColors(int n, int[] i, uint[] c);
[DllImport("user32.dll")] public static extern uint GetSysColor(int i);
[DllImport("user32.dll")] public static extern void mouse_event(uint f, int x, int y, uint d, IntPtr e);
[DllImport("user32.dll")] public static extern bool LockWorkStation();
[DllImport("gdi32.dll", CharSet=CharSet.Unicode)] public static extern int AddFontResourceW(string f);
[DllImport("gdi32.dll", CharSet=CharSet.Unicode)] public static extern bool RemoveFontResourceW(string f);
'@
$all = [IntPtr]0xFFFF
function Say($text) { Start-Sleep 2; $s = (Get-Date -Format 'HH:mm:ss') + ' -- ' + $text; Write-Output $s; Add-Content SysInfoLive.txt $s -Encoding ASCII -ErrorAction SilentlyContinue }
function Tell($message, $text) { $r = [IntPtr]::Zero; [void][U.W]::SendMessageTimeoutW($all, $message, [IntPtr]::Zero, $text, 2, 2000, [ref]$r) }

Remove-Item SysInfoLive.txt -ErrorAction SilentlyContinue
$p = Start-Process .\SysInfoLive.exe '90 form props' -PassThru
Say 'clipboard, twice (ClipboardChanged x2)'
Set-Clipboard 'one'; Start-Sleep 1; Set-Clipboard 'two'
Say 'clock a minute on and back (TimeChanged)'
Set-Date (Get-Date).AddMinutes(1) | Out-Null; Start-Sleep 1; Set-Date (Get-Date).AddMinutes(-1) | Out-Null
Say 'lines of the wheel (SettingChanged 105 x2)'
[void][U.W]::SystemParametersInfoW(105, 4, [IntPtr]::Zero, 2); Start-Sleep 1; [void][U.W]::SystemParametersInfoW(105, 3, [IntPtr]::Zero, 2)
Say 'a system color and back (SysColorsChanged x2)'
$was = [U.W]::GetSysColor(24); [void][U.W]::SetSysColors(1, @(24), @([uint32]0xFF)); Start-Sleep 1; [void][U.W]::SetSysColors(1, @(24), @([uint32]$was))
Say 'dark and light (ThemeChanged x2)'
$k = 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Themes\Personalize'
Set-ItemProperty $k AppsUseLightTheme 0; Tell 26 'ImmersiveColorSet'; Start-Sleep 2; Set-ItemProperty $k AppsUseLightTheme 1; Tell 26 'ImmersiveColorSet'
Say 'regional settings (LocaleChanged)'
Tell 26 'intl'
Say 'a font (FontsChanged x2)'
Copy-Item C:\Windows\Fonts\arial.ttf .\one.ttf -Force
[void][U.W]::AddFontResourceW("$PWD\one.ttf"); Tell 29 $null; Start-Sleep 1; [void][U.W]::RemoveFontResourceW("$PWD\one.ttf"); Tell 29 $null
Say 'another program in front, then closed (ProgramDeactivated, ProgramActivated)'
$n = Start-Process mspaint -PassThru; Start-Sleep 4; Stop-Process -Id $n.Id -ErrorAction SilentlyContinue
Say 'a disk of a file (DeviceArrival, DeviceRemoveComplete, type 2)'
$v = "$PWD\disk.vhd"
"create vdisk file=`"$v`" maximum=64`nattach vdisk`ncreate partition primary`nformat quick`nassign" | Set-Content d1.txt; diskpart /s d1.txt | Out-Null; Start-Sleep 3
"select vdisk file=`"$v`"`ndetach vdisk" | Set-Content d2.txt; diskpart /s d2.txt | Out-Null
Say 'network off and on (NetworkChanged False, True)'
$a = @(Get-NetAdapter -Physical | Where-Object Status -eq 'Up')
$a | Disable-NetAdapter -Confirm:$false; Start-Sleep 5; $a | Enable-NetAdapter -Confirm:$false; Start-Sleep 8
Say 'monitor off and on (MonitorPower False, True)'
[void][U.W]::PostMessageW($all, 0x112, [IntPtr]0xF170, [IntPtr]2); Start-Sleep 4; [U.W]::mouse_event(1, 5, 5, 0, [IntPtr]::Zero)
Say 'locked (SessionLocked); unlock it by hand (SessionUnlocked)'
[void][U.W]::LockWorkStation()
$p.WaitForExit(120000) | Out-Null
Remove-Item one.ttf, d1.txt, d2.txt, disk.vhd -ErrorAction SilentlyContinue
Get-Content SysInfoLive.txt
