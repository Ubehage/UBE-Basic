# The job tests/windows7/run.sh runs inside the Windows 7 VM (through the workspace's tools/vmtest: its files come on
# the VM's DVD, its results go back as guest properties). PowerShell 2 safe. Each made program first runs hidden (its
# exit code and output, compared with the expected text that came with it); then they are shown on the screen: a
# console with their output (the step "console shown", when run.sh takes a screenshot), and the windowed program's
# error box ("box shown"), read, then closed with its own button.
$res = @()
$d = Split-Path -Parent $MyInvocation.MyCommand.Path
$job = (Get-Content (Join-Path $d 'job.txt')).Trim()
$vbc = $null
foreach ($c in @("$env:SystemRoot\System32\VBoxControl.exe", "$env:SystemRoot\Sysnative\VBoxControl.exe", "$env:ProgramFiles\Oracle\VirtualBox Guest Additions\VBoxControl.exe")) { if ((-not $vbc) -and (Test-Path $c)) { $vbc = $c } }
function Prop($n, $v) { & $vbc --nologo guestproperty set $n $v | Out-Null }
function Step($s) { Prop "/PT/step" ((Get-Date).ToString('HH:mm:ss') + ' ' + $s) }
Add-Type @"
using System;
using System.Text;
using System.Runtime.InteropServices;
public static class U {
    public delegate bool EnumProc(IntPtr h, IntPtr l);
    [DllImport("user32.dll")] public static extern bool EnumWindows(EnumProc cb, IntPtr l);
    [DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr h, out uint pid);
    [DllImport("user32.dll")] public static extern bool IsWindowVisible(IntPtr h);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] public static extern int GetClassName(IntPtr h, StringBuilder s, int n);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] public static extern IntPtr SendMessage(IntPtr h, uint m, IntPtr w, StringBuilder l);
    [DllImport("user32.dll")] public static extern bool PostMessage(IntPtr h, uint m, IntPtr w, IntPtr l);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] public static extern IntPtr FindWindowEx(IntPtr p, IntPtr after, string cls, string title);
    public static IntPtr Child(IntPtr p, IntPtr after, string cls) { return FindWindowEx(p, after, cls, null); }
    public static IntPtr FindDialog(uint pid) {
        IntPtr found = IntPtr.Zero;
        EnumWindows(delegate(IntPtr h, IntPtr l) {
            uint p; GetWindowThreadProcessId(h, out p);
            if (p == pid && IsWindowVisible(h)) {
                StringBuilder s = new StringBuilder(64); GetClassName(h, s, 64);
                if (s.ToString() == "#32770") { found = h; return false; }
            }
            return true;
        }, IntPtr.Zero);
        return found;
    }
    public static string Text(IntPtr h) { StringBuilder s = new StringBuilder(2048); SendMessage(h, 0x000D, (IntPtr)2048, s); return s.ToString(); }
}
"@

$res += "os " + [Environment]::OSVersion.VersionString + ", PowerShell " + $PSVersionTable.PSVersion + ", pointer " + [IntPtr]::Size
$w = Join-Path $env:TEMP 'ube-windows7'
if (Test-Path $w) { Remove-Item -Recurse -Force $w }
New-Item -ItemType Directory $w | Out-Null
Copy-Item (Join-Path $d '*.exe') $w
Step "hidden runs"
foreach ($n in @('thread', 'fallback', 'all')) {
  $psi = New-Object System.Diagnostics.ProcessStartInfo
  $psi.FileName = (Join-Path $w "$n.exe"); $psi.WorkingDirectory = $w; $psi.Arguments = 'hidden'
  $psi.UseShellExecute = $false; $psi.RedirectStandardOutput = $true; $psi.CreateNoWindow = $true
  try {
    $p = [Diagnostics.Process]::Start($psi)
    $t = $p.StandardOutput.ReadToEnd()
    if ($p.WaitForExit(30000)) {
      $want = [IO.File]::ReadAllText((Join-Path $d "$n.txt")).Replace("`r`n", "`n").Trim()
      $got = $t.Replace("`r`n", "`n").Trim()
      $verdict = 'FAIL'; if (($p.ExitCode -eq 0) -and ($got -eq $want)) { $verdict = 'PASS' }
      $res += ("{0} {1}: exit {2} [{3}]" -f $verdict, $n, $p.ExitCode, ($got -replace "`n", ' | '))
    } else { $res += "FAIL ${n}: still running after 30 s" }
  } catch { $res += "FAIL ${n}: start failed: " + $_.Exception.Message }
}

Step "console"
$show = @('@echo off', "cd /d $w", 'echo === UBE on Windows 7: the programs started from cmd ===')
foreach ($n in @('thread', 'fallback', 'all')) { $show += "echo --- $n.exe"; $show += "$n.exe seen"; $show += "echo --- $n exit %errorlevel%" }
[IO.File]::WriteAllLines((Join-Path $w 'show.cmd'), $show)
$cmd = Start-Process cmd.exe -ArgumentList '/k', (Join-Path $w 'show.cmd') -WorkingDirectory $w -PassThru
Start-Sleep 12
Step "console shown"
Start-Sleep 15
if (-not $cmd.HasExited) { $cmd.Kill() }

Step "box"
$box = Start-Process (Join-Path $w 'box.exe') -WorkingDirectory $w -PassThru
$boxHandle = $box.Handle
$dlg = [IntPtr]::Zero
for ($i = 0; $i -lt 40; $i++) { Start-Sleep -Milliseconds 250; $dlg = [U]::FindDialog([uint32]$box.Id); if ($dlg -ne [IntPtr]::Zero) { break } }
Start-Sleep 2
if ($dlg -eq [IntPtr]::Zero) {
  $res += "FAIL box: no dialog of box.exe in 10 s; exited " + $box.HasExited
  Step "box missing"; Start-Sleep 15
} else {
  $texts = @(); $c = [IntPtr]::Zero
  while ($true) { $c = [U]::Child($dlg, $c, 'Static'); if ($c -eq [IntPtr]::Zero) { break }; $t = [U]::Text($c); if ($t) { $texts += $t } }
  $title = [U]::Text($dlg); $text = ($texts -join ' / ').Replace("`r`n", ' ').Replace("`n", ' ')
  $verdict = 'FAIL'; if (($title -eq 'box') -and ($text -eq "Run-time error '5':  Invalid procedure call or argument")) { $verdict = 'PASS' }
  $res += "$verdict box: title [$title] text [$text]"
  Step "box shown"
  Start-Sleep 15
  $button = [U]::Child($dlg, [IntPtr]::Zero, 'Button')
  $label = [U]::Text($button)
  [void][U]::PostMessage($button, 0x00F5, [IntPtr]::Zero, [IntPtr]::Zero)
  if ($box.WaitForExit(10000)) {
    $verdict = 'FAIL'; if (($label -eq 'OK') -and ($box.ExitCode -eq 1)) { $verdict = 'PASS' }
    $res += ("{0} box: closed with its button [{1}], exit {2}" -f $verdict, $label, $box.ExitCode)
  } else { $res += "FAIL box: still running 10 s after its button [$label]"; $box.Kill() }
}
Step "results"
$text = ($res -join "`n"); $chunks = @(); for ($i = 0; $i -lt $text.Length; $i += 120) { $chunks += $text.Substring($i, [Math]::Min(120, $text.Length - $i)) }
for ($i = 0; $i -lt $chunks.Count; $i++) { Prop "/PT/$job/$i" ([Convert]::ToBase64String([Text.Encoding]::UTF8.GetBytes($chunks[$i]))) }
Prop "/PT/$job/n" $chunks.Count
Clear-Host
$res | ForEach-Object { Write-Host $_ }
