# Tests that the compiler's temporary files survive other programs opening them while it works (0.0.296). Git Bash's
# ls -l, indexers and antivirus scanners open a new file for a moment; until 0.0.295 the compiler opened its files with
# no sharing, so reopening the IR file (program.ll, written piece by piece) failed with "A temporary file in ... cannot
# be written: ... used by another process" whenever such a reader held it.
#
# The script compiles a program with a 16 MB String constant (its IR is written in many pieces, about 2 s), while it
# opens every file in the compiler's temporary folder (%TEMP%\ube-<compiler's process>-*) as such readers do, each in
# its own run:
#   - "polling reader" (like ls -l in a loop): opens each file for reading, sharing read, write and delete, holds it
#     2 ms, closes it, again and again;
#   - "scanner sharing write" (like an indexer): opens each file once per change of its size, sharing read and write
#     but not delete, and holds it 100 ms;
#   - "scanner sharing read only": the same, sharing read only (the compiler must wait for it to close the file);
#   - "slow scanner sharing read only" and "slow scanner sharing read and delete" (like an antivirus scanner looking at a
#     large new file): open each file once, the first time it is seen, sharing read only, or read and delete, and hold
#     it 3 s. Until the second fix round of 0.0.296 the compiler gave up after half a second ("A temporary file in ...
#     cannot be written: ... used by another process"); it now tries for up to 30 s.
# Each run must make the program (exit code 0, no message), the program must print its constant's length, and the
# temporary folder must be gone when the compiler has ended. Checked too: the reader really opened the files.
# Then (third fix round of 0.0.296; Test-OutputHeld and Test-HeldForGood below):
#   - the existing output program held for 1 s at the start, by a reader sharing read only, or "delete pending" (a
#     classic delete waiting for its holder: opening it gives error 5), and delete pending for 5 s when the program is
#     moved into place: the compile must wait and succeed (the check at the start waits at most 2 s, fourth fix round);
#     and a reader sharing read, write and delete (as scanners and indexers do) holding it for 5 s at the move: it must
#     wait and succeed too (sixth fix round: Windows' move gives "Access denied" for such a reader as well, and the
#     compile failed at once);
#   - the output program still running (it must fail at once, naming the program's process) or held for good by a
#     reader (it must fail after 2 s): Test-OutputRunning, fourth fix round; and the running program compiled to by its
#     short (8.3) path and by a hard link of another name (it must fail at once too, fifth fix round: until then the
#     short path waited 2 s and blamed "another program");
#   - program.ll held 5 s, then the output held for good at the final move, delete pending, by a reader sharing read
#     only, or by one sharing read, write and delete (sixth fix round): the message
#     must say the output's own wait (about 25 s, what is left of the compile's 30 s), not 30 s
#     (Test-OutputHeldAfterWait, fifth fix round; a reader there made the compile fail at once with "Access denied",
#     and one sharing delete still did until the sixth fix round);
#   - program.ll held for the whole compile: the compile must fail after one wait of 30 s, not two, with a message that
#     names the file and the wait, and the next compile must remove the folder left behind.
# Every run has a time limit (90 s); nothing opens a window. About 5 minutes in all.
#
# Usage: powershell -NoProfile -File tests/temp-file-shared.ps1 -Compiler <path to ube.exe or ube.com>
# The compiler needs its std-lib in its own folder or one folder up. Exit code 0 when all went well.
param(
    [Parameter(Mandatory = $true)][string]$Compiler,
    [int]$Repeat = 2
)
$ErrorActionPreference = 'Stop'
$Compiler = (Resolve-Path $Compiler).Path
$Temp = [IO.Path]::GetTempPath()
$Work = Join-Path $Temp ('ube-shared-test-' + [guid]::NewGuid().ToString('N'))
$LimitMs = 90000
$Doubles = 18
$Expected = [string](64 * [math]::Pow(2, $Doubles))
$Utf8 = New-Object System.Text.UTF8Encoding($false)

New-Item -ItemType Directory -Path $Work | Out-Null
$lines = @('Option Explicit', 'Const K0 = "0123456789ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz.,"')
for ($i = 1; $i -le $Doubles; $i++) { $lines += ('Const K{0} = K{1} & K{1}' -f $i, ($i - 1)) }
$lines += 'Sub Main()', '  Console.Show', ('  Console.WriteText CStr(Len(K{0})) & vbLf' -f $Doubles), 'End Sub'
[IO.File]::WriteAllText((Join-Path $Work 'Program.bas'), (($lines -join "`r`n") + "`r`n"), $Utf8)

# Starts a program hidden with pipes for its standard handles; returns the process and its two read tasks.
function Start-Hidden([string]$File, [string]$Arguments) {
    $info = New-Object System.Diagnostics.ProcessStartInfo
    $info.FileName = $File
    $info.Arguments = $Arguments
    $info.UseShellExecute = $false
    $info.CreateNoWindow = $true
    $info.RedirectStandardInput = $true
    $info.RedirectStandardOutput = $true
    $info.RedirectStandardError = $true
    $info.StandardOutputEncoding = $Utf8
    $info.StandardErrorEncoding = $Utf8
    $process = [Diagnostics.Process]::Start($info)
    $process.StandardInput.Close()
    return @{ Process = $process; Out = $process.StandardOutput.ReadToEndAsync(); Err = $process.StandardError.ReadToEndAsync() }
}

# Waits for a program Start-Hidden started, at most LimitMs, and stops it (and what it started) after that; returns its
# exit code (-1 when it was stopped), standard output and standard error.
function Wait-Hidden($started, [string]$What, [int]$LimitMs) {
    $process = $started.Process
    $code = -1
    if ($process.WaitForExit($LimitMs)) {
        $process.WaitForExit()
        $code = $process.ExitCode
    } else {
        Write-Host "STOPPED: $What ran longer than $LimitMs ms"
        & taskkill.exe /T /F /PID $process.Id 2>&1 | Out-Null
        [void]$process.WaitForExit(5000)
    }
    if (-not [Threading.Tasks.Task]::WaitAll(@($started.Out, $started.Err), 10000)) {
        Write-Host "STOPPED: the pipes of $What stayed open 10 s after it ended"
        return @{ Exit = -1; Out = ''; Err = '' }
    }
    return @{ Exit = $code; Out = $started.Out.Result; Err = $started.Err.Result }
}

# Compiles Program.bas while a reader of the given kind opens the compiler's temporary files; returns "" when all
# went well, else what went wrong.
function Test-Reader([string]$Kind) {
    $exe = Join-Path $Work 'Program.exe'
    if (Test-Path $exe) { Remove-Item -Force $exe }
    $started = Start-Hidden $Compiler ('"' + (Join-Path $Work 'Program.bas') + '" "' + $exe + '"')
    $process = $started.Process
    $perFile = $false
    switch ($Kind) {
        'polling reader' { $share = [IO.FileShare]'ReadWrite, Delete'; $holdMs = 2; $once = $false }
        'scanner sharing write' { $share = [IO.FileShare]'ReadWrite'; $holdMs = 100; $once = $true }
        'scanner sharing read only' { $share = [IO.FileShare]'Read'; $holdMs = 100; $once = $true }
        'slow scanner sharing read only' { $share = [IO.FileShare]'Read'; $holdMs = 3000; $once = $true; $perFile = $true }
        'slow scanner sharing read and delete' { $share = [IO.FileShare]'Read, Delete'; $holdMs = 3000; $once = $true; $perFile = $true }
    }
    $opened = 0
    $done = @{}
    $folders = @{}
    $clock = [Diagnostics.Stopwatch]::StartNew()
    while ((-not $process.HasExited) -and ($clock.ElapsedMilliseconds -lt $LimitMs)) {
        $found = @()
        try { $found = [IO.Directory]::GetDirectories($Temp, ('ube-' + $process.Id + '-*')) } catch { }
        if ($found.Count -eq 0) { Start-Sleep -Milliseconds 1 }
        foreach ($folder in $found) {
            $folders[$folder] = $true
            $files = @()
            try { $files = [IO.Directory]::GetFiles($folder) } catch { }
            foreach ($file in $files) {
                # A scanner looks at each size of a file once (its size is read without opening it).
                $key = ''
                try { $key = $file + '|' + (New-Object IO.FileInfo $file).Length } catch { continue }
                if ($perFile) { $key = $file }
                if ($once -and $done.ContainsKey($key)) { continue }
                try {
                    $handle = [IO.File]::Open($file, [IO.FileMode]::Open, [IO.FileAccess]::Read, $share)
                } catch { continue }
                $done[$key] = $true
                $opened++
                Start-Sleep -Milliseconds $holdMs
                $handle.Close()
            }
        }
    }
    $result = Wait-Hidden $started "the compiler (with a $Kind)" ([math]::Max(1000, $LimitMs - $clock.ElapsedMilliseconds))
    $problems = @()
    if ($result.Exit -ne 0) { $problems += "the compiler gave exit code $($result.Exit)" }
    if ($result.Err.Trim() -ne '' -or $result.Out.Trim() -ne '') { $problems += ('the compiler said: ' + ($result.Err + $result.Out).Trim()) }
    if ($opened -eq 0) { $problems += 'the reader opened no temporary file (nothing was tested)' }
    foreach ($folder in $folders.Keys) {
        if (Test-Path $folder) { $problems += "the temporary folder $folder is left: " + ((Get-ChildItem $folder | ForEach-Object { $_.Name }) -join ', ') }
    }
    if ($result.Exit -eq 0) {
        if (-not (Test-Path $exe)) {
            $problems += 'no program was made'
        } else {
            $ran = Wait-Hidden (Start-Hidden $exe '') 'the made program' 30000
            if (($ran.Exit -ne 0) -or ($ran.Out.Trim() -ne $Expected)) { $problems += "the made program gave exit code $($ran.Exit) and printed '$($ran.Out.Trim())', not '$Expected'" }
        }
    }
    Write-Host ("  {0}: {1} opens, {2} ms" -f $Kind, $opened, $clock.ElapsedMilliseconds)
    return ($problems -join '; ')
}

# Windows' classic (not POSIX) delete: Mark opens a file with DELETE access, sharing everything, and sets its delete
# disposition (FileDispositionInfo); while that handle stays open the file is "delete pending", and opening its name
# fails with error 5 and the status STATUS_DELETE_PENDING (Probe says what an open for writing gets: "5 C0000056").
Add-Type -TypeDefinition @'
using System;
using System.Runtime.InteropServices;
public static class UbeDeletePending {
    [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
    static extern IntPtr CreateFileW(string name, uint access, uint share, IntPtr security, uint disposition, uint flags, IntPtr template);
    [DllImport("kernel32.dll", SetLastError = true)]
    static extern bool SetFileInformationByHandle(IntPtr handle, int infoClass, ref byte info, uint size);
    [DllImport("kernel32.dll")]
    public static extern bool CloseHandle(IntPtr handle);
    [DllImport("ntdll.dll")]
    static extern int RtlGetLastNtStatus();
    public static IntPtr Mark(string path) {
        IntPtr handle = CreateFileW(path, 0x10000, 7, IntPtr.Zero, 3, 0, IntPtr.Zero);
        if (handle == new IntPtr(-1)) { throw new Exception("cannot open " + path + " for DELETE: error " + Marshal.GetLastWin32Error()); }
        byte delete = 1;
        if (!SetFileInformationByHandle(handle, 4, ref delete, 1)) { int e = Marshal.GetLastWin32Error(); CloseHandle(handle); throw new Exception("cannot set the delete disposition: error " + e); }
        return handle;
    }
    public static string Probe(string path) {
        IntPtr handle = CreateFileW(path, 0x40000000, 1, IntPtr.Zero, 4, 0x80, IntPtr.Zero);
        int error = Marshal.GetLastWin32Error();
        int status = RtlGetLastNtStatus();
        if (handle != new IntPtr(-1)) { CloseHandle(handle); return "opened"; }
        return error.ToString() + " " + status.ToString("X8");
    }
}
'@

# The temporary folders a compiler (its process Id) made: %TEMP%\ube-<Id>-*.
function Get-CompilerFolders([int]$Id) {
    try { return @([IO.Directory]::GetDirectories($Temp, ('ube-' + $Id + '-*'))) } catch { return @() }
}

# Runs the made program and returns "" when it printed the constant's length, else what went wrong.
function Test-Made([string]$exe) {
    if (-not (Test-Path $exe)) { return 'no program was made' }
    $ran = Wait-Hidden (Start-Hidden $exe '') 'the made program' 30000
    if (($ran.Exit -ne 0) -or ($ran.Out.Trim() -ne $Expected)) { return "the made program gave exit code $($ran.Exit) and printed '$($ran.Out.Trim())', not '$Expected'" }
    return ''
}

# A reader holds program.ll (sharing read only) for the whole compile (third fix round of 0.0.296: the compiler waited
# 30 s to write it, then 30 s more in its clean-up, 60.6 s, and its message named only the folder). The compiler must
# fail after one wait of about 30 s (at most 45 s after the hold began) with a message that names program.ll by its path
# and says how long it waited; the file is left, and the next compile's clean-up removes the folder.
function Test-HeldForGood {
    $exe = Join-Path $Work 'Program.exe'
    if (Test-Path $exe) { Remove-Item -Force $exe }
    $started = Start-Hidden $Compiler ('"' + (Join-Path $Work 'Program.bas') + '" "' + $exe + '"')
    $process = $started.Process
    $clock = [Diagnostics.Stopwatch]::StartNew()
    $handle = $null
    $held = ''
    $heldAt = 0
    while ((-not $process.HasExited) -and ($handle -eq $null) -and ($clock.ElapsedMilliseconds -lt 20000)) {
        foreach ($folder in (Get-CompilerFolders $process.Id)) {
            $ll = Join-Path $folder 'program.ll'
            if (Test-Path $ll) { try { $handle = [IO.File]::Open($ll, 'Open', 'Read', 'Read'); $held = $ll; $heldAt = $clock.ElapsedMilliseconds } catch { } }
        }
    }
    $result = Wait-Hidden $started 'the compiler (with program.ll held for good)' 70000
    $endedAt = $clock.ElapsedMilliseconds
    if ($handle) { $handle.Close() }
    $problems = @()
    if ($held -eq '') { return 'program.ll was never held (nothing was tested)' }
    $said = ($result.Err + $result.Out).Trim()
    if ($result.Exit -eq 0) { $problems += 'the compiler succeeded although program.ll was held' }
    if (($endedAt - $heldAt) -gt 45000) { $problems += "the compiler ended $($endedAt - $heldAt) ms after the hold began (one wait of 30 s expected)" }
    if (($endedAt - $heldAt) -lt 29000) { $problems += "the compiler ended $($endedAt - $heldAt) ms after the hold began: it did not wait 30 s" }
    if ($said.IndexOf('"' + $held + '"') -lt 0) { $problems += "the message does not name `"$held`": $said" }
    if ($said.IndexOf('held by another program; waited 30 s') -lt 0) { $problems += "the message does not say how long it waited: $said" }
    Write-Host ("  program.ll held for good: ended {0} ms after the hold began: {1}" -f ($endedAt - $heldAt), $said)
    # The next compile removes the folder that was left.
    $left = Split-Path $held
    $next = Wait-Hidden (Start-Hidden $Compiler ('"' + (Join-Path $Work 'Program.bas') + '" "' + $exe + '"')) 'the next compiler' 60000
    if ($next.Exit -ne 0) { $problems += "the next compile gave exit code $($next.Exit): $(($next.Err + $next.Out).Trim())" }
    if (Test-Path $left) { $problems += "the next compile left the folder $left" }
    return ($problems -join '; ')
}

# The existing output program is held for a moment at the start: by a reader sharing read only (third fix round of
# 0.0.296: the compile failed at once, in 28 ms), or while its classic delete waits for a holder ("delete pending",
# error 5 with STATUS_DELETE_PENDING: until then the error-5 wait was never run by a test, as Windows 11 deletes with
# POSIX semantics). The kinds "at the move" mark it delete pending, or open it as a reader sharing read, write and
# delete (sixth fix round), only once the compiler's temporary folder is there, and hold it 5 s, so that the final move
# meets it. The compile must succeed after waiting (it ends after the holder lets go).
function Test-OutputHeld([string]$Kind) {
    $exe = Join-Path $Work 'Program.exe'
    $problems = @()
    if (-not (Test-Path $exe)) { [IO.File]::WriteAllText($exe, 'old output') }
    $holdMs = 3000
    # The check at the start waits at most 2 s for a holder that is not a running program (fourth fix round): held 1 s.
    if (($Kind -eq 'old output held sharing read') -or ($Kind -eq 'old output delete pending')) { $holdMs = 1000 }
    $handle = $null
    $pending = [IntPtr]::Zero
    $clock = [Diagnostics.Stopwatch]::StartNew()
    if ($Kind -eq 'old output held sharing read') {
        $handle = [IO.File]::Open($exe, 'Open', 'Read', 'Read')
    } elseif ($Kind -eq 'old output delete pending') {
        $pending = [UbeDeletePending]::Mark($exe)
        $probe = [UbeDeletePending]::Probe($exe)
        if ($probe -ne '5 C0000056') { $problems += "the old output is not delete pending: an open got '$probe', not '5 C0000056'" }
    }
    $started = Start-Hidden $Compiler ('"' + (Join-Path $Work 'Program.bas') + '" "' + $exe + '"')
    $process = $started.Process
    if (($Kind -eq 'old output delete pending at the move') -or ($Kind -eq 'old output held sharing read, write and delete at the move')) {
        while ((-not $process.HasExited) -and ((Get-CompilerFolders $process.Id).Count -eq 0) -and ($clock.ElapsedMilliseconds -lt 20000)) { Start-Sleep -Milliseconds 1 }
        if (-not $process.HasExited) {
            if ($Kind -eq 'old output held sharing read, write and delete at the move') {
                $handle = [IO.File]::Open($exe, 'Open', 'Read', 'ReadWrite, Delete')
            } else {
                $pending = [UbeDeletePending]::Mark($exe)
                $probe = [UbeDeletePending]::Probe($exe)
                if ($probe -ne '5 C0000056') { $problems += "the old output is not delete pending: an open got '$probe', not '5 C0000056'" }
            }
            $holdMs = $clock.ElapsedMilliseconds + 5000
        } else {
            $problems += 'the compiler ended before its temporary folder was seen'
        }
    }
    while ((-not $process.HasExited) -and ($clock.ElapsedMilliseconds -lt $holdMs)) { Start-Sleep -Milliseconds 20 }
    $releasedAt = $clock.ElapsedMilliseconds
    if ($handle) { $handle.Close() }
    if ($pending -ne [IntPtr]::Zero) { [void][UbeDeletePending]::CloseHandle($pending) }
    $result = Wait-Hidden $started "the compiler (with the $Kind)" 60000
    $endedAt = $clock.ElapsedMilliseconds
    if ($result.Exit -ne 0) { $problems += "the compiler gave exit code $($result.Exit): $(($result.Err + $result.Out).Trim())" }
    elseif ($endedAt -lt ($releasedAt - 50)) { $problems += "the compiler ended at $endedAt ms, before the holder let go at $releasedAt ms (nothing was tested)" }
    else { $made = Test-Made $exe; if ($made -ne '') { $problems += $made } }
    Write-Host ("  {0}: let go at {1} ms, compiler ended at {2} ms" -f $Kind, $releasedAt, $endedAt)
    return ($problems -join '; ')
}

# The output program is still running (fourth fix round of 0.0.296: the check at the start waited 30 s for it, then
# failed; 0.0.295 failed at once). A program that sleeps 60 s is made, started hidden, and compiled again to the same
# file: the compiler must fail within 5 s, saying that the program is still running and naming its process. Then the
# output is held for good by a reader sharing read only: the compiler must fail after about 2 s (at most 6 s), saying
# that another program holds it and that it waited 2 s. The running program is also compiled to by its short (8.3)
# path and by a hard link of another name: the file's identity decides, so these fail at once too (fifth fix round of
# 0.0.296; the sleeper's name is longer than 8.3 so that its short path differs).
function Test-OutputRunning {
    $problems = @()
    $sleeperSource = Join-Path $Work 'Sleeper.bas'
    $sleeper = Join-Path $Work 'sleeperprogram.exe'
    $lines = @('Option Explicit', 'Private Declare Sub Sleep Lib "kernel32" (ByVal Milliseconds As Long)', 'Sub Main()', '  Sleep 60000', 'End Sub')
    [IO.File]::WriteAllText($sleeperSource, (($lines -join "`r`n") + "`r`n"), $Utf8)
    $made = Wait-Hidden (Start-Hidden $Compiler ('"' + $sleeperSource + '" "' + $sleeper + '"')) 'the compiler (making the sleeper)' 60000
    if ($made.Exit -ne 0) { return "the sleeper could not be made: exit code $($made.Exit): $(($made.Err + $made.Out).Trim())" }
    $running = Start-Hidden $sleeper ''
    Start-Sleep -Milliseconds 500
    try {
        $clock = [Diagnostics.Stopwatch]::StartNew()
        $again = Wait-Hidden (Start-Hidden $Compiler ('"' + $sleeperSource + '" "' + $sleeper + '"')) 'the compiler (sleeper running)' 60000
        $ms = $clock.ElapsedMilliseconds
        $said = ($again.Err + $again.Out).Trim()
        Write-Host ("  output program still running: ended after {0} ms: {1}" -f $ms, $said)
        if ($running.Process.HasExited) { $problems += 'the sleeper had ended (nothing was tested)' }
        if ($again.Exit -ne 2) { $problems += "the compiler gave exit code $($again.Exit), not 2" }
        if ($ms -gt 5000) { $problems += "the compiler took $ms ms (it must fail at once)" }
        if ($said.IndexOf('"' + $sleeper + '"') -lt 0) { $problems += "the message does not name `"$sleeper`"" }
        if ($said.IndexOf('the program is still running') -lt 0) { $problems += 'the message does not say that the program is still running' }
        if ($said.IndexOf('(process ' + $running.Process.Id + ')') -lt 0) { $problems += "the message does not name process $($running.Process.Id)" }
        # The same program by its short path and by a hard link of another name.
        $short = (New-Object -ComObject Scripting.FileSystemObject).GetFile($sleeper).ShortPath
        $link = Join-Path $Work 'other-name.exe'
        if (Test-Path $link) { Remove-Item -Force $link }
        & cmd.exe /c mklink /H "$link" "$sleeper" 2>&1 | Out-Null
        foreach ($other in @(@('short path', $short), @('hard link', $link))) {
            if ($other[0] -eq 'short path' -and $short -eq $sleeper) { $problems += 'the sleeper has no short (8.3) path on this drive (nothing was tested)'; continue }
            if ($other[0] -eq 'hard link' -and -not (Test-Path $link)) { $problems += 'the hard link could not be made (nothing was tested)'; continue }
            $clock = [Diagnostics.Stopwatch]::StartNew()
            $again = Wait-Hidden (Start-Hidden $Compiler ('"' + $sleeperSource + '" "' + $other[1] + '"')) "the compiler (sleeper running, $($other[0]))" 60000
            $ms = $clock.ElapsedMilliseconds
            $said = ($again.Err + $again.Out).Trim()
            Write-Host ("  output program still running, by its {0} {1}: ended after {2} ms: {3}" -f $other[0], $other[1], $ms, $said)
            if ($running.Process.HasExited) { $problems += "$($other[0]): the sleeper had ended (nothing was tested)" }
            if ($again.Exit -ne 2) { $problems += "$($other[0]): the compiler gave exit code $($again.Exit), not 2" }
            if ($ms -gt 1500) { $problems += "$($other[0]): the compiler took $ms ms (it must fail at once)" }
            if ($said.IndexOf('the program is still running') -lt 0) { $problems += "$($other[0]): the message does not say that the program is still running" }
            if ($said.IndexOf('(process ' + $running.Process.Id + ')') -lt 0) { $problems += "$($other[0]): the message does not name process $($running.Process.Id)" }
        }
    } finally {
        try { if (-not $running.Process.HasExited) { $running.Process.Kill() } } catch { }
        [void]$running.Process.WaitForExit(5000)
        $link = Join-Path $Work 'other-name.exe'
        if (Test-Path $link) { try { Remove-Item -Force $link } catch { } }
    }
    # Held for good by a reader (not a running program).
    if (-not (Test-Path $sleeper)) { $problems += 'the sleeper is gone (a compile above removed it): held for good was not tested'; return ($problems -join '; ') }
    $handle = [IO.File]::Open($sleeper, 'Open', 'Read', 'Read')
    try {
        $clock = [Diagnostics.Stopwatch]::StartNew()
        $held = Wait-Hidden (Start-Hidden $Compiler ('"' + $sleeperSource + '" "' + $sleeper + '"')) 'the compiler (output held for good)' 60000
        $ms = $clock.ElapsedMilliseconds
        $said = ($held.Err + $held.Out).Trim()
        Write-Host ("  output program held for good: ended after {0} ms: {1}" -f $ms, $said)
        if ($held.Exit -ne 2) { $problems += "held for good: the compiler gave exit code $($held.Exit), not 2" }
        if (($ms -gt 6000) -or ($ms -lt 1900)) { $problems += "held for good: the compiler took $ms ms (about 2 s expected)" }
        if ($said.IndexOf('held by another program; waited 2 s') -lt 0) { $problems += 'held for good: the message does not say that another program holds it and that it waited 2 s' }
    } finally {
        $handle.Close()
    }
    return ($problems -join '; ')
}

# program.ll is held about 5 s (sharing read only) and let go; then the existing output is held for good, so that the
# final move waits for what is left of the compile's 30 s (fourth fix round of 0.0.296 made the message say the file's
# own wait; until then it said the compile's wait in all, 30 s). Kind: 'delete pending' (a classic delete that waits for
# its holder, as in Test-OutputHeld) or 'reader' (a reader sharing read only: MoveFileExW gives error 5 then, and until
# the fifth fix round the compile failed at once with "Access denied") or 'reader sharing read, write and delete' (MoveFileExW
# gives error 5 too; until the sixth fix round the compile still failed at once there). The compile must fail with a message that names
# the output, says why, that it waited about 25 s (20 to 28), and that the compile's 30 s are used up.
function Test-OutputHeldAfterWait([string]$Kind) {
    $exe = Join-Path $Work 'Program.exe'
    if (-not (Test-Path $exe)) { [IO.File]::WriteAllText($exe, 'old output') }
    $started = Start-Hidden $Compiler ('"' + (Join-Path $Work 'Program.bas') + '" "' + $exe + '"')
    $process = $started.Process
    $clock = [Diagnostics.Stopwatch]::StartNew()
    $handle = $null
    $output = $null
    $pending = [IntPtr]::Zero
    $heldAt = -1
    $problems = @()
    while ((-not $process.HasExited) -and ($handle -eq $null) -and ($clock.ElapsedMilliseconds -lt 20000)) {
        foreach ($folder in (Get-CompilerFolders $process.Id)) {
            $ll = Join-Path $folder 'program.ll'
            if (Test-Path $ll) { try { $handle = [IO.File]::Open($ll, 'Open', 'Read', 'Read'); $heldAt = $clock.ElapsedMilliseconds } catch { } }
        }
    }
    try {
        if ($handle -eq $null) { return 'program.ll was never held (nothing was tested)' }
        while ((-not $process.HasExited) -and ($clock.ElapsedMilliseconds -lt ($heldAt + 5000))) { Start-Sleep -Milliseconds 20 }
        $handle.Close(); $handle = $null
        if ($Kind -eq 'reader') {
            $output = [IO.File]::Open($exe, 'Open', 'Read', 'Read')
        } elseif ($Kind -eq 'reader sharing read, write and delete') {
            $output = [IO.File]::Open($exe, 'Open', 'Read', 'ReadWrite, Delete')
        } else {
            $pending = [UbeDeletePending]::Mark($exe)
            $probe = [UbeDeletePending]::Probe($exe)
            if ($probe -ne '5 C0000056') { $problems += "the old output is not delete pending: an open got '$probe', not '5 C0000056'" }
        }
        $result = Wait-Hidden $started "the compiler (program.ll held 5 s, then the output held for good: $Kind)" 70000
    } finally {
        if ($handle) { $handle.Close() }
        if ($output) { $output.Close() }
        if ($pending -ne [IntPtr]::Zero) { [void][UbeDeletePending]::CloseHandle($pending) }
    }
    $endedAt = $clock.ElapsedMilliseconds
    $said = ($result.Err + $result.Out).Trim()
    Write-Host ("  program.ll held 5 s, then the output held for good ({0}): ended {1} ms after program.ll was held: {2}" -f $Kind, ($endedAt - $heldAt), $said)
    $why = 'it is being deleted, and another program still holds it; waited '
    if ($Kind -like 'reader*') { $why = 'it is held by another program; waited ' }
    if ($result.Exit -ne 2) { $problems += "the compiler gave exit code $($result.Exit), not 2" }
    if ($said.IndexOf('The output program "' + $exe + '" cannot be written: ' + $why) -lt 0) { $problems += "the message does not say '$why'" }
    elseif ($said -match 'still holds it; waited (\d+) s|held by another program; waited (\d+) s') {
        $waited = [int]($Matches[1] + $Matches[2])
        if (($waited -lt 20) -or ($waited -gt 28)) { $problems += "the message says the compiler waited $waited s for the output (about 25 s expected: its own wait, not the compile's 30 s)" }
    }
    if ($said.IndexOf("the compile's 30 s for files other programs hold are used up") -lt 0) { $problems += "the message does not say that the compile's 30 s are used up" }
    if (($endedAt - $heldAt) -gt 45000) { $problems += "the compiler ended $($endedAt - $heldAt) ms after program.ll was held (about 30 s expected)" }
    # The next compile removes the folder that was left.
    $next = Wait-Hidden (Start-Hidden $Compiler ('"' + (Join-Path $Work 'Program.bas') + '" "' + $exe + '"')) 'the next compiler' 60000
    if ($next.Exit -ne 0) { $problems += "the next compile gave exit code $($next.Exit): $(($next.Err + $next.Out).Trim())" }
    return ($problems -join '; ')
}

$failed = 0
$runs = 0
foreach ($kind in 'polling reader', 'scanner sharing write', 'scanner sharing read only', 'slow scanner sharing read only', 'slow scanner sharing read and delete') {
    for ($n = 1; $n -le $Repeat; $n++) {
        $runs++
        $problem = Test-Reader $kind
        if ($problem -ne '') {
            $failed++
            Write-Host "FAIL ($kind, run $n): $problem"
        }
    }
}
foreach ($kind in 'old output held sharing read', 'old output delete pending', 'old output delete pending at the move', 'old output held sharing read, write and delete at the move') {
    $runs++
    $problem = Test-OutputHeld $kind
    if ($problem -ne '') {
        $failed++
        Write-Host "FAIL ($kind): $problem"
    }
}
$runs++
$problem = Test-OutputRunning
if ($problem -ne '') {
    $failed++
    Write-Host "FAIL (output program running or held for good): $problem"
}
foreach ($kind in 'delete pending', 'reader', 'reader sharing read, write and delete') {
    $runs++
    $problem = Test-OutputHeldAfterWait $kind
    if ($problem -ne '') {
        $failed++
        Write-Host "FAIL (program.ll held 5 s, then the output held for good: $kind): $problem"
    }
}
$runs++
$problem = Test-HeldForGood
if ($problem -ne '') {
    $failed++
    Write-Host "FAIL (program.ll held for good): $problem"
}

# Removes the work folder; the made program may be held a moment by a scanner, so a few tries.
for ($try = 1; $try -le 20 -and (Test-Path $Work); $try++) {
    try { Remove-Item -Recurse -Force $Work } catch { Start-Sleep -Milliseconds 500 }
}
if (Test-Path $Work) { Write-Host "Note: the work folder $Work could not be removed within 10 s" }

Write-Host ("{0} of {1} runs passed" -f ($runs - $failed), $runs)
if ($failed -gt 0) { exit 1 }
exit 0
