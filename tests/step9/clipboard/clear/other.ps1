# .NET at the clipboard, beside ClearClip.exe: each picture as ClearClip put it there, read from the format "PNG" and from the plain bitmap,
# compared with the file; then one that .NET puts there, for ClearClip to take. Writes other.txt.
Add-Type -AssemblyName System.Windows.Forms, System.Drawing, PresentationCore, WindowsBase
Set-Location $PSScriptRoot
Remove-Item other.txt, taken.txt -ErrorAction SilentlyContinue
function Say($t) { Add-Content other.txt $t }
foreach ($f in 'soft.png', 'rgba-laced.png', 'palette4.png', 'cross.gif', 'soft32.ico', 'disc4.ico', 'turns.cur', 'rgb24.bmp') {
    Start-Process .\ClearClip.exe "put $f 0" -Wait
    $o = [Windows.Forms.Clipboard]::GetDataObject()
    $names = ($o.GetFormats($false) -join ', ')
    if (-not $o.GetDataPresent('PNG', $false)) { Say "${f}: no PNG; $names"; continue }
    $s = $o.GetData('PNG', $false)
    $b = New-Object Drawing.Bitmap $s
    $w = [Windows.Media.Imaging.BitmapFrame]::Create((New-Object IO.MemoryStream (, $s.ToArray())))      # WPF reads it too
    $b.Save("$PWD\from-$f.png")
    $clear = 0; $part = 0; $other = 0; $white = 0
    $a = $null; if ($f -match 'png|gif') { $a = New-Object Drawing.Bitmap "$PWD\$f" }
    $d = $o.GetData('DeviceIndependentBitmap', $false).ToArray()
    for ($y = 0; $y -lt $b.Height; $y++) { for ($x = 0; $x -lt $b.Width; $x++) {
        $c = $b.GetPixel($x, $y)
        if ($c.A -eq 0) { $clear++ } elseif ($c.A -lt 255) { $part++ }
        if ($a) { $e = $a.GetPixel($x, $y); if ($e.A -ne $c.A -or ($c.A -and $e.ToArgb() -ne $c.ToArgb())) { $other++ } }
        $p = 40 + (($b.Height - 1 - $y) * $b.Width + $x) * 4                       # the plain one: the same on white
        if ([Math]::Abs($d[$p] - ($c.B * $c.A + 255 * (255 - $c.A)) / 255) -gt 1.6) { $white++ }
    } }
    Say "${f}: $($b.Width) x $($b.Height), $($b.PixelFormat), WPF $($w.Format), clear $clear, half clear $part, other than the file $other, plain one not on white $white"
    if ($f -eq 'soft.png') { Say "  $names" }
}
$o = New-Object Windows.Forms.DataObject
$m = New-Object IO.MemoryStream (, [IO.File]::ReadAllBytes("$PWD\soft.png"))
$o.SetData('PNG', $false, $m)
[Windows.Forms.Clipboard]::SetDataObject($o, $true)
Start-Process .\ClearClip.exe 'take soft.png' -Wait
Say "alone as PNG: $(Get-Content taken.txt -Tail 1)"
$o.SetImage((New-Object Drawing.Bitmap "$PWD\rgb24.bmp"))
$o.SetData('PNG', $false, (New-Object IO.MemoryStream (, [byte[]](1..99))))
[Windows.Forms.Clipboard]::SetDataObject($o, $true)
Start-Process .\ClearClip.exe 'take rgb24.bmp' -Wait
Say "a PNG that is no good, with a bitmap: $(Get-Content taken.txt -Tail 1)"
