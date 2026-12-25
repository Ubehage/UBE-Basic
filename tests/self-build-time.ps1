# Times the self-build against a fixed yardstick, so that the times of different versions and different days can be
# compared. A self-build time alone changes with the source it builds (every version adds code) and with the PC's speed
# that day; this script takes both out:
# - the reference: a fixed source, the compiler of 0.0.301 (commit fa22db1a with its library), taken from Git with
#   "git archive" into a work folder, never from the working tree;
# - the yardstick: a fixed compiler, 0.0.301's own ube.com (builds\history\0.0.301\ube.com, kept on this PC only).
# The reference is built with its own library, also by the new compiler. So a later version whose compiler calls a
# library routine that the reference's library does not have yet (for a construct in the reference's source: a new
# routine for a Currency compared with a Variant, say) cannot build the reference, and this script fails: then move the
# reference forward to a newer committed version and the yardstick to that version's compiler in builds\history
# (-Reference and -Yardstick, and the defaults below). Times from before and after such a move are not comparable.
# Each round builds, one after the other: the yardstick on the reference, the new compiler on the reference, and the new
# compiler on its own source (bootstrap\UBE64.ube with the repository's library). The PC's speed that day shows in the
# yardstick's time; the new compiler's own speed shows in its time on the same reference, as the ratio new / yardstick.
# Every build is split into front (UBE's own work: the time to the first LLVM tool, between the tools and after them),
# clang, and link (lld-link and llvm-dlltool). For that the compiler finds stand-ins of the LLVM tools (made here with
# Add-Type) that run the real tools and write down when each one ran; a stand-in's own start (about 30 to 60 ms, timed
# from its process's creation, which Windows gives to about 16 ms) counts as the tool's time, not the front's.
#
# Usage: powershell -NoProfile -File tests/self-build-time.ps1 -Compiler <new ube.com> [-Rounds 5]
#        [-Yardstick <ube.com>] [-Reference <commit>]
# Needs Git and the LLVM tools (in ProgramW6432\LLVM\bin, as the compiler finds them). Exit code 0 when every build
# made its program. Keep the PC otherwise quiet while it runs: 5 rounds of 3 builds take about 8 minutes (a build took 32 s in 0.0.302).
param(
    [Parameter(Mandatory = $true)][string]$Compiler,
    [int]$Rounds = 5,
    [string]$Yardstick = '',
    [string]$Reference = 'fa22db1a'
)
$ErrorActionPreference = 'Stop'
[Threading.Thread]::CurrentThread.CurrentCulture = [Globalization.CultureInfo]::InvariantCulture
$Root = Split-Path -Parent (Split-Path -Parent $MyInvocation.MyCommand.Path)
if ($Yardstick -eq '') { $Yardstick = Join-Path $Root 'builds\history\0.0.301\ube.com' }
foreach ($file in $Compiler, $Yardstick) {
    if (-not (Test-Path -LiteralPath $file)) { Write-Output "FAIL the compiler $file is not there"; exit 1 }
}
$Compiler = (Resolve-Path -LiteralPath $Compiler).Path
$Yardstick = (Resolve-Path -LiteralPath $Yardstick).Path
$RealLlvm = Join-Path $env:ProgramW6432 'LLVM\bin'
if (-not (Test-Path (Join-Path $RealLlvm 'clang.exe'))) { Write-Output "FAIL LLVM is not in $RealLlvm"; exit 1 }
# The longest one build may take before it counts as hung (one took 32 s in 0.0.302).
$BuildLimitMs = 300000
$Work = Join-Path ([IO.Path]::GetTempPath()) ('ube-time-' + [guid]::NewGuid().ToString('N'))

# The stand-in of an LLVM tool: started as <stand-ins>\LLVM\bin\<tool>.exe, it runs <UBE_REAL_LLVM>\<tool>.exe with the
# same command line and handles, and appends "<tool> <start> <end>" to the file UBE_TOOL_TIMES names (DateTime ticks,
# UTC; the start is its own process's creation).
$StandIn = @'
using System;
using System.Diagnostics;
using System.IO;
public static class StandIn {
  public static int Main() {
    Process self = Process.GetCurrentProcess();
    long created = self.StartTime.ToUniversalTime().Ticks;
    string tool = Path.GetFileNameWithoutExtension(self.MainModule.FileName);
    string line = Environment.CommandLine;
    int at = 0;
    if (line.StartsWith("\"")) { at = line.IndexOf('"', 1); at = (at < 0) ? line.Length : at + 1; }
    else { while ((at < line.Length) && (line[at] != ' ') && (line[at] != '\t')) at++; }
    ProcessStartInfo info = new ProcessStartInfo(Path.Combine(Environment.GetEnvironmentVariable("UBE_REAL_LLVM"), tool + ".exe"));
    info.Arguments = line.Substring(at).TrimStart(' ', '\t');
    info.UseShellExecute = false;
    Process run = Process.Start(info);
    run.WaitForExit();
    long ended = DateTime.UtcNow.Ticks;
    File.AppendAllText(Environment.GetEnvironmentVariable("UBE_TOOL_TIMES"), tool + " " + created + " " + ended + "\r\n");
    return run.ExitCode;
  }
}
'@

# Runs one build with the stand-ins; returns its times in milliseconds (Total, Front, Clang, Link) or $null.
function Invoke-Build($e) {
    $times = Join-Path $Work 'tool-times.txt'
    if (Test-Path $times) { Remove-Item $times }
    if (Test-Path $e.Output) { Remove-Item $e.Output }
    $info = New-Object System.Diagnostics.ProcessStartInfo
    $info.FileName = $e.Compiler
    $info.Arguments = '"' + $e.Project + '" "' + $e.Output + '"'
    $info.UseShellExecute = $false
    $info.CreateNoWindow = $true
    $info.RedirectStandardOutput = $true
    $info.RedirectStandardError = $true
    $info.EnvironmentVariables['ProgramW6432'] = (Join-Path $Work 'stand-ins')
    $info.EnvironmentVariables['UBE_REAL_LLVM'] = $RealLlvm
    $info.EnvironmentVariables['UBE_TOOL_TIMES'] = $times
    $watch = [Diagnostics.Stopwatch]::StartNew()
    $process = [Diagnostics.Process]::Start($info)
    $outTask = $process.StandardOutput.ReadToEndAsync()
    $errTask = $process.StandardError.ReadToEndAsync()
    if (-not $process.WaitForExit($BuildLimitMs)) {
        & taskkill.exe /T /F /PID $process.Id 2>&1 | Out-Null
        Write-Output ("FAIL {0}: still running after {1} ms, stopped" -f $e.Name, $BuildLimitMs)
        return $null
    }
    $process.WaitForExit()
    $watch.Stop()
    if (-not [Threading.Tasks.Task]::WaitAll(@($outTask, $errTask), 10000)) {
        Write-Output ("FAIL {0}: its pipes stayed open 10 s after it ended" -f $e.Name)
        return $null
    }
    if (($process.ExitCode -ne 0) -or -not (Test-Path $e.Output)) {
        Write-Output ("FAIL {0}: exit code {1}" -f $e.Name, $process.ExitCode)
        ($errTask.Result -split "`r?`n") | Select-Object -First 20 | ForEach-Object { Write-Output "  $_" }
        return $null
    }
    $r = @{ Total = $watch.Elapsed.TotalMilliseconds; Clang = 0.0; Link = 0.0 }
    if (-not (Test-Path $times)) { Write-Output ("FAIL {0}: the LLVM stand-ins wrote no times" -f $e.Name); return $null }
    foreach ($line in (Get-Content $times)) {
        $w = $line -split ' '
        $ms = ([int64]$w[2] - [int64]$w[1]) / 10000.0
        if ($w[0] -eq 'clang') { $r.Clang += $ms } else { $r.Link += $ms }
    }
    $r.Front = $r.Total - $r.Clang - $r.Link
    return $r
}

function Get-Median($values) { $s = @($values | Sort-Object); return $s[[int][Math]::Floor($s.Count / 2)] }

$ok = $true
try {
    New-Item -ItemType Directory -Path $Work | Out-Null
    # The reference source, from Git.
    $tar = Join-Path $Work 'reference.tar'
    & git -C $Root archive --format=tar -o $tar $Reference
    if ($LASTEXITCODE -ne 0) { Write-Output "FAIL git archive $Reference"; exit 1 }
    New-Item -ItemType Directory -Path (Join-Path $Work 'ref') | Out-Null
    & (Join-Path $env:SystemRoot 'System32\tar.exe') -x -f $tar -C (Join-Path $Work 'ref')
    if ($LASTEXITCODE -ne 0) { Write-Output 'FAIL unpacking the reference'; exit 1 }
    # Each compiler finds the library one folder up: the reference's own for the two builds of the reference, the
    # repository's for the new compiler's own source.
    foreach ($place in 'ref\yardstick', 'ref\new', 'own\new', 'stand-ins\LLVM\bin', 'out') { New-Item -ItemType Directory -Force -Path (Join-Path $Work $place) | Out-Null }
    Copy-Item -Recurse (Join-Path $Root 'std-lib') (Join-Path $Work 'own\std-lib')
    Copy-Item $Yardstick (Join-Path $Work 'ref\yardstick\ube.com')
    Copy-Item $Compiler (Join-Path $Work 'ref\new\ube.com')
    Copy-Item $Compiler (Join-Path $Work 'own\new\ube.com')
    $standInExe = Join-Path $Work 'stand-in.exe'
    Add-Type -TypeDefinition $StandIn -OutputAssembly $standInExe -OutputType ConsoleApplication
    foreach ($tool in 'clang', 'lld-link', 'llvm-dlltool', 'ld.lld') { Copy-Item $standInExe (Join-Path $Work "stand-ins\LLVM\bin\$tool.exe") }
    $refProject = Join-Path $Work 'ref\bootstrap\UBE64.ube'
    $builds = @(
        @{ Name = 'yardstick on reference'; Compiler = (Join-Path $Work 'ref\yardstick\ube.com'); Project = $refProject; Output = (Join-Path $Work 'out\y.com') },
        @{ Name = 'new on reference'; Compiler = (Join-Path $Work 'ref\new\ube.com'); Project = $refProject; Output = (Join-Path $Work 'out\n.com') },
        @{ Name = 'new on own source'; Compiler = (Join-Path $Work 'own\new\ube.com'); Project = (Join-Path $Root 'bootstrap\UBE64.ube'); Output = (Join-Path $Work 'out\o.com') }
    )
    $results = @{}
    foreach ($e in $builds) { $results[$e.Name] = @{ Total = @(); Front = @(); Clang = @(); Link = @() } }
    :rounds for ($i = 1; $i -le $Rounds; $i++) {
        foreach ($e in $builds) {
            $r = Invoke-Build $e
            if ($null -eq $r) { $ok = $false; break rounds }
            foreach ($k in 'Total', 'Front', 'Clang', 'Link') { $results[$e.Name][$k] += $r[$k] }
            Write-Output ("round {0}, {1}: {2:N0} ms (front {3:N0}, clang {4:N0}, link {5:N0})" -f $i, $e.Name, $r.Total, $r.Front, $r.Clang, $r.Link)
        }
    }
    if ($ok) {
        Write-Output ("Medians of {0} rounds, [lowest-highest], in ms:" -f $Rounds)
        foreach ($e in $builds) {
            $x = $results[$e.Name]
            $line = '  ' + $e.Name + ':'
            foreach ($k in 'Total', 'Front', 'Clang', 'Link') {
                $line += (" {0} {1:N0} [{2:N0}-{3:N0}]" -f $k.ToLower(), (Get-Median $x[$k]), ($x[$k] | Measure-Object -Minimum).Minimum, ($x[$k] | Measure-Object -Maximum).Maximum)
            }
            Write-Output $line
        }
        $y = $results['yardstick on reference']
        $n = $results['new on reference']
        Write-Output ("new / yardstick on the reference: total {0:N3}, front {1:N3}, clang {2:N3}" -f ((Get-Median $n.Total) / (Get-Median $y.Total)), ((Get-Median $n.Front) / (Get-Median $y.Front)), ((Get-Median $n.Clang) / (Get-Median $y.Clang)))
    }
} finally {
    Remove-Item -Recurse -Force $Work -ErrorAction SilentlyContinue
}
if ($ok) { exit 0 } else { exit 1 }
