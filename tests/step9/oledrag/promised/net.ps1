# net.ps1 picture [png] : a .NET window that takes the picture Promised.exe promises, as a DIB first or as PNG first, and compares every dot with
# the file; it moves the mouse itself. What it saw goes to the console, the screen to shot.png.
param($file = "soft.png", $first = "dib")
Add-Type -AssemblyName System.Windows.Forms, System.Drawing
Add-Type 'using System;using System.Runtime.InteropServices;public class M{[DllImport("user32.dll")]public static extern void mouse_event(uint f,int x,int y,uint d,IntPtr e);[DllImport("user32.dll")]public static extern bool SetProcessDPIAware();}'
[void][M]::SetProcessDPIAware()
$log = New-Object System.Collections.ArrayList
function Say($s) { [void]$log.Add($s) }
function Listed($d) { ($d.GetFormats($false)) -join ',' }
$f = New-Object Windows.Forms.Form; $f.Text = 'NET'; $f.StartPosition = 'Manual'; $f.Location = '500,60'; $f.Size = '300,260'; $f.AllowDrop = $true; $f.TopMost = $true; $f.BackColor = 'Red'
$f.Add_DragEnter({ $_.Effect = 'Copy'; Say ("enter: PNG there " + $_.Data.GetDataPresent('PNG', $false) + "; listed " + (Listed $_.Data)) })
$f.Add_DragDrop({
  $d = $_.Data
  Say ("drop, before the answer: PNG there " + $d.GetDataPresent('PNG', $false) + "; listed " + (Listed $d))
  if ($first -eq "dib") { $b = $d.GetData("DeviceIndependentBitmap", $false); Say ("asked for DIB: " + $b.Length + " bytes") }
  Say ("after the answer: PNG there " + $d.GetDataPresent('PNG', $false) + "; listed " + (Listed $d))
  $p = $d.GetData('PNG', $false)
  if ($p) { $i = New-Object Drawing.Bitmap $p; $o = New-Object Drawing.Bitmap "$PWD\$file"; $n = 0
    for ($y = 0; $y -lt $o.Height; $y++) { for ($x = 0; $x -lt $o.Width; $x++) { if ($o.GetPixel($x,$y).ToArgb() -ne $i.GetPixel($x,$y).ToArgb()) { $n++ } } }
    Say ("PNG " + $i.Width + " x " + $i.Height + ", dots other than the file: " + $n); $f.BackgroundImageLayout = 'None'; $f.BackgroundImage = $i } else { Say "no PNG" }
})
$steps = @(@(90,120,0),@(90,120,2),@(100,121,0),@(120,125,0),@(420,300,0),@(620,200,0),@(625,202,0),@(626,203,0),@(626,203,4))
$k = 0; $t = New-Object Windows.Forms.Timer; $t.Interval = 250
$t.Add_Tick({ if ($script:k -lt $steps.Count) { $s = $steps[$script:k]; [Windows.Forms.Cursor]::Position = New-Object Drawing.Point $s[0], $s[1]; if ($s[2]) { [M]::mouse_event($s[2],0,0,0,[IntPtr]::Zero) } }
  if ($script:k -eq 14) { $b = New-Object Drawing.Bitmap 900, 400; $g = [Drawing.Graphics]::FromImage($b); $g.CopyFromScreen(0,0,0,0,$b.Size); $b.Save("$PWD\shot.png") }
  if ($script:k -gt 16) { $f.Close() }; $script:k++ })
Remove-Item source.txt -ErrorAction Ignore
$p = Start-Process "$PWD\Promised.exe" -ArgumentList $file -WorkingDirectory $PWD -PassThru
Start-Sleep 2; Remove-Item shot.png -ErrorAction Ignore; $t.Start(); [void]$f.ShowDialog()
if (-not $p.HasExited) { $p.Kill() }
$log; '-- source'; Get-Content source.txt
