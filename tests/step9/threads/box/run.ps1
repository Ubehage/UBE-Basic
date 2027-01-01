# run.ps1 RUNS SECONDS P01,P02,.. [busy threads] : runs the programs in this folder so often, each with a time limit (Windows; on Linux: run.pl)
param([int]$n, [int]$lim, [string]$names, [int]$load = 0)
$ErrorActionPreference = 'SilentlyContinue'; $busy = $null
if ($load) { $busy = Start-Process .\Load.exe $load -PassThru }
foreach ($p in $names.Split(',')) { for ($i = 1; $i -le $n; $i++) {
    Remove-Item "$p.log"; $t = Get-Date; $x = Start-Process ".\$p.exe" -PassThru; $null = $x.Handle; $end = 0
    while (-not $x.WaitForExit(200)) {
        $s = ((Get-Date) - $t).TotalSeconds
        if (-not $end -and (Select-String -Path "$p.log" -Pattern 'RESULT' -Quiet)) { $end = $s + 8 }
        if ($s -gt $lim -or ($end -and $s -gt $end)) { break }
    }
    if ($x.HasExited) { $r = $x.ExitCode } else {
        $r = 'TIMEOUT'; if ($end) { $r = 'NOEND' }
        Add-Type -A System.Windows.Forms, System.Drawing; $b = New-Object Drawing.Bitmap 1024, 768
        [Drawing.Graphics]::FromImage($b).CopyFromScreen(0, 0, 0, 0, $b.Size); $b.Save("$pwd\hang-$p-$i.png"); $x.Kill(); $x.WaitForExit()
    }
    "== $p run $i code $r $(((Get-Date) - $t).TotalSeconds.ToString('0.0')) s $(Get-Content "$p.log" | Select-String 'RESULT' | Select-Object -Last 1)"
    Get-Content "$p.log" | Select-String 'WRONG|HANG|ticks|:: ' | Select-Object -First 12 | ForEach-Object { "   $_" }
} }
if ($busy) { $busy.Kill() }
