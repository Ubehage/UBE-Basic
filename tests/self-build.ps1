# Builds the 64-bit compiler three times and checks that it builds itself. It comes in two forms from the same
# source: ube.com (bootstrap/UBE64.ube, Console=Yes: a console program, for a terminal) and ube.exe
# (bootstrap/UBE64NoConsole.ube, Console=No: opens no window, for a program such as an IDE that starts it and
# reads its messages through pipes). The seed (made by VB6 from bootstrap/UBE.vbp) compiles both into stage 1;
# stage 1's ube.com compiles ube.com into stage 2 and stage 1's ube.exe compiles ube.exe, and so on to stage 3.
# Checked:
# - each form's three stages are the same program, byte for byte apart from the link time in the header;
# - ube.com has the console subsystem (3) and ube.exe the windows subsystem (2), and their two project files are the same
#   apart from Console= and ExeName32= (so they list the same modules). Since 0.0.300 fix round 3 the programs differ in
#   more than the subsystem: a console program carries no code for the box that shows a run-time error;
# - both behave the same when started with pipes, as a parent such as an IDE starts them: the same messages on
#   standard error, nothing on standard output, the same exit codes (2 without arguments, 1 for a source with an
#   error, 0 for a program made).
# Reports how long each build took; stage 2's ube.com time is the self-build time (UBE built by UBE).
#
# Usage: powershell -NoProfile -File tests/self-build.ps1 -Compiler <path to the seed's ube.exe> [-OutDir <folder>]
# With -OutDir, stage 2's ube.com and ube.exe are copied there (for tests/run-tests.ps1 and builds/). Exit code 0
# when all went well.
param(
    [Parameter(Mandatory = $true)][string]$Compiler,
    [string]$OutDir = ''
)
$ErrorActionPreference = 'Stop'
$Root = Split-Path -Parent (Split-Path -Parent $MyInvocation.MyCommand.Path)
# The two forms: the file each is made as, and its project.
$Forms = @(
    @{ File = 'ube.com'; Project = (Join-Path $Root 'bootstrap\UBE64.ube'); Subsystem = 3 },
    @{ File = 'ube.exe'; Project = (Join-Path $Root 'bootstrap\UBE64NoConsole.ube'); Subsystem = 2 }
)
$Compiler = (Resolve-Path $Compiler).Path
$Work = Join-Path ([IO.Path]::GetTempPath()) ('ube-self-' + [guid]::NewGuid().ToString('N'))
# The longest one compile may take before it counts as hung (a stage took about 15 s in 0.0.293).
$BuildLimitMs = 300000
$Utf8 = New-Object System.Text.UTF8Encoding($false)

# Every stage is in a folder of its own under Work, with the repository's library one folder up.
New-Item -ItemType Directory -Path $Work | Out-Null
Copy-Item -Recurse (Join-Path $Root 'std-lib') (Join-Path $Work 'std-lib')
foreach ($name in 'seed', 'stage1', 'stage2', 'stage3', 'try') { New-Item -ItemType Directory -Path (Join-Path $Work $name) | Out-Null }
Copy-Item $Compiler (Join-Path $Work 'seed\ube.exe')

# Runs a program hidden with pipes for its standard handles, as a parent such as an IDE starts the compiler;
# returns its exit code (-1 when it was stopped after LimitMs), standard output and standard error.
function Invoke-Piped([string]$File, [string]$Arguments, [int]$LimitMs) {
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
    $outTask = $process.StandardOutput.ReadToEndAsync()
    $errTask = $process.StandardError.ReadToEndAsync()
    $code = -1
    if ($process.WaitForExit($LimitMs)) {
        $process.WaitForExit()
        $code = $process.ExitCode
    } else {
        Write-Host "STOPPED: $File $Arguments ran longer than $LimitMs ms"
        # Ends the whole tree: clang and lld-link inherit the compiler's pipes and would keep them open.
        & taskkill.exe /T /F /PID $process.Id 2>&1 | Out-Null
        [void]$process.WaitForExit(5000)
    }
    # The pipes close when every program holding them has ended; wait for that with a limit too.
    if (-not [Threading.Tasks.Task]::WaitAll(@($outTask, $errTask), 10000)) {
        Write-Host "STOPPED: the pipes of $File $Arguments stayed open 10 s after it ended"
        return @{ Exit = -1; Out = ''; Err = '' }
    }
    return @{ Exit = $code; Out = $outTask.Result; Err = $errTask.Result }
}

# Runs one stage's compiler (From\FromFile) on a form's project, making To\<form's file>; returns its time in
# milliseconds, or -1 when it failed.
function Build($from, $fromFile, $to, $form) {
    $exe = Join-Path $Work "$from\$fromFile"
    $out = Join-Path $Work ("$to\" + $form.File)
    $watch = [Diagnostics.Stopwatch]::StartNew()
    $run = Invoke-Piped $exe ('"' + $form.Project + '" "' + $out + '"') $BuildLimitMs
    $watch.Stop()
    if (($run.Exit -ne 0) -or -not (Test-Path $out)) {
        Write-Host ("FAIL {0}\{1}: the compiler {2}\{3} gave exit code {4}" -f $to, $form.File, $from, $fromFile, $run.Exit)
        ($run.Err -split "`r?`n") | Select-Object -First 20 | ForEach-Object { Write-Host "  $_" }
        return -1
    }
    return $watch.ElapsedMilliseconds
}

# Where the PE header is in a program's bytes (its place is at 60).
function PeAt([byte[]]$x) { return [BitConverter]::ToInt32($x, 60) }

# Tells whether two programs are the same apart from the link time (TimeDateStamp, 4 bytes at 8 after the PE
# signature).
function Same([string]$a, [string]$b) {
    $x = [IO.File]::ReadAllBytes((Join-Path $Work $a))
    $y = [IO.File]::ReadAllBytes((Join-Path $Work $b))
    if ($x.Length -ne $y.Length) { return $false }
    $stamp = (PeAt $x) + 8
    for ($i = 0; $i -lt $x.Length; $i++) {
        if (($i -ge $stamp) -and ($i -lt ($stamp + 4))) { continue }
        if ($x[$i] -ne $y[$i]) { return $false }
    }
    return $true
}

# Returns a program's subsystem (3 console, 2 windows).
function Subsystem([string]$a) {
    $x = [IO.File]::ReadAllBytes((Join-Path $Work $a))
    return [BitConverter]::ToUInt16($x, (PeAt $x) + 92)
}

$ok = $true
try {
    $times = @{}
    foreach ($form in $Forms) {
        if (-not (Test-Path $form.Project)) { Write-Output ("FAIL the project {0} of {1} is missing" -f $form.Project, $form.File); $ok = $false }
    }
    if ($ok) {
        :stages foreach ($step in @(@('seed', 'stage1'), @('stage1', 'stage2'), @('stage2', 'stage3'))) {
            foreach ($form in $Forms) {
                # The seed makes both; after it each form builds its own next stage.
                if ($step[0] -eq 'seed') { $fromFile = 'ube.exe' } else { $fromFile = $form.File }
                $ms = Build $step[0] $fromFile $step[1] $form
                if ($ms -lt 0) { $ok = $false; break stages }
                $times[$step[1] + '\' + $form.File] = $ms
                Write-Output ("{0}\{1} built by {2}\{3}: {4} ms" -f $step[1], $form.File, $step[0], $fromFile, $ms)
            }
        }
    }
    if ($ok) {
        foreach ($form in $Forms) {
            $f = $form.File
            if (-not (Same "stage1\$f" "stage2\$f")) { Write-Output "FAIL stage 2's $f differs from stage 1's"; $ok = $false }
            if (-not (Same "stage2\$f" "stage3\$f")) { Write-Output "FAIL stage 3's $f differs from stage 2's"; $ok = $false }
            $s = Subsystem "stage2\$f"
            if ($s -ne $form.Subsystem) { Write-Output ("FAIL {0} has subsystem {1}, not {2}" -f $f, $s, $form.Subsystem); $ok = $false }
        }
        # The two project files list the same modules: they differ only in Console= and ExeName32=.
        $comLines = @(Get-Content -LiteralPath $Forms[0].Project | Where-Object { $_ -notmatch '^(Console|ExeName32)=' })
        $exeLines = @(Get-Content -LiteralPath $Forms[1].Project | Where-Object { $_ -notmatch '^(Console|ExeName32)=' })
        if (($comLines -join "`n") -ne ($exeLines -join "`n")) { Write-Output 'FAIL bootstrap\UBE64.ube and bootstrap\UBE64NoConsole.ube differ in more than Console= and ExeName32='; $ok = $false }
    }
    if ($ok) {
        # Both started with pipes: no arguments, a source with an error, a program that compiles.
        $bad = Join-Path $Work 'try\Bad.bas'
        $good = Join-Path $Work 'try\Good.bas'
        [IO.File]::WriteAllText($bad, "Sub Main()`r`n  Dim X As Long`r`n  X = `r`nEnd Sub`r`n", $Utf8)
        [IO.File]::WriteAllText($good, "Sub Main()`r`n  Dim X As Long`r`n  X = 1`r`nEnd Sub`r`n", $Utf8)
        $tries = @(
            @{ What = 'without arguments'; Arguments = ''; Exit = 2; Says = 'Usage: ube' },
            @{ What = 'a source with an error'; Arguments = ('"' + $bad + '" "' + (Join-Path $Work 'try\Bad.exe') + '"'); Exit = 1; Says = 'Bad.bas' },
            @{ What = 'a program that compiles'; Arguments = ''; Exit = 0; Says = '' }
        )
        foreach ($t in $tries) {
            $results = @{}
            foreach ($form in $Forms) {
                $made = Join-Path $Work ('try\Good-' + $form.File + '.exe')
                $arguments = $t.Arguments
                if ($t.Exit -eq 0) { $arguments = '"' + $good + '" "' + $made + '"' }
                $run = Invoke-Piped (Join-Path $Work ('stage2\' + $form.File)) $arguments 60000
                $results[$form.File] = $run
                if ($run.Exit -ne $t.Exit) { Write-Output ("FAIL {0} {1}: exit code {2}, expected {3}" -f $form.File, $t.What, $run.Exit, $t.Exit); $ok = $false }
                if ($run.Out.Length -gt 0) { Write-Output ("FAIL {0} {1}: wrote to standard output: {2}" -f $form.File, $t.What, $run.Out.Trim()); $ok = $false }
                if (($t.Says -ne '') -and ($run.Err -notlike ('*' + $t.Says + '*'))) { Write-Output ("FAIL {0} {1}: its message has no '{2}': '{3}'" -f $form.File, $t.What, $t.Says, $run.Err.Trim()); $ok = $false }
                if (($t.Exit -eq 0) -and -not (Test-Path $made)) { Write-Output ("FAIL {0} {1}: no program made" -f $form.File, $t.What); $ok = $false }
            }
            # The messages are the same but for the made program's name.
            $comErr = $results['ube.com'].Err.Replace('Good-ube.com.exe', 'Good.exe')
            $exeErr = $results['ube.exe'].Err.Replace('Good-ube.exe.exe', 'Good.exe')
            if ($comErr -ne $exeErr) { Write-Output ("FAIL {0}: ube.com said '{1}', ube.exe said '{2}'" -f $t.What, $comErr.Trim(), $exeErr.Trim()); $ok = $false }
        }
        if ($ok) { Write-Output 'ube.com (console) and ube.exe (no window) come from the same modules and give the same messages and exit codes through pipes.' }
    }
    if ($ok) {
        Write-Output ("The compiler builds itself: stages 1 to 3 are the same program, ube.com and ube.exe each ({0} bytes). Self-build time: {1} ms (ube.com), {2} ms (ube.exe)." -f (Get-Item (Join-Path $Work 'stage2\ube.com')).Length, $times['stage2\ube.com'], $times['stage2\ube.exe'])
        if ($OutDir -ne '') {
            if (-not (Test-Path $OutDir)) { New-Item -ItemType Directory -Path $OutDir | Out-Null }
            foreach ($form in $Forms) { Copy-Item (Join-Path $Work ('stage2\' + $form.File)) (Join-Path $OutDir $form.File) -Force }
        }
    }
} finally {
    Remove-Item -Recurse -Force $Work -ErrorAction SilentlyContinue
}
if ($ok) { exit 0 } else { exit 1 }
