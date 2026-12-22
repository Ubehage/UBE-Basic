# Tests that the compiler makes programs whatever characters the temporary folder's path holds (0.0.296, second fix
# round). Until then a % in TEMP made every compile fail: LLVM's tools write their output through a temporary file
# whose name they make from the output's path, replacing each % in it with a random character, so llvm-dlltool and
# clang wrote into a folder that does not exist ("llvm-dlltool.exe failed with exit code 1: no such file or
# directory"). Since then the tools run in the temporary folder and are given only the names of their files there.
#
# For each folder name below, the script makes a folder of that name, starts the compiler with TEMP and TMP set to it,
# and checks that the program is made (exit code 0, no message), that it prints its long constant (which goes through
# strings.bin and the assembler's .incbin) and that the compiler's temporary folder is gone afterwards. Every compile
# has a time limit (60 s); nothing opens a window.
#
# Usage: powershell -NoProfile -File tests/temp-folder-special.ps1 -Compiler <path to ube.exe or ube.com>
# The compiler needs its std-lib in its own folder or one folder up. Exit code 0 when all went well.
param(
    [Parameter(Mandatory = $true)][string]$Compiler
)
$ErrorActionPreference = 'Stop'
$Compiler = (Resolve-Path $Compiler).Path
$Root = Join-Path ([IO.Path]::GetTempPath()) ('ube-special-test-' + [guid]::NewGuid().ToString('N'))
$LimitMs = 60000
$Utf8 = New-Object System.Text.UTF8Encoding($false)
# The names of the temporary folders tried: a %, the characters cmd.exe and the shells treat specially, a space,
# letters outside ASCII (written as code points, so this script stays ASCII).
$Names = @(
    'pct%x',
    '%TEMP%',
    'a%20b%',
    ('sp ace ! ^ & '' ( ) ; , = # [ ] { } ~ ' + [char]0xE6 + [char]0xF8 + [char]0xE5),
    ('x' + [char]0x3042 + [char]0x4E2D + '%')
)
$Text = ('0123456789' * 10)

New-Item -ItemType Directory -Path $Root | Out-Null
$source = Join-Path $Root 'Program.bas'
$lines = @('Option Explicit', ('Const LONG_TEXT = "' + $Text + '"'), 'Sub Main()', '  Console.Show', '  Console.WriteText LONG_TEXT & vbLf', 'End Sub')
[IO.File]::WriteAllText($source, (($lines -join "`r`n") + "`r`n"), $Utf8)

# Runs a program hidden with pipes and the environment variables in Environment set; returns its exit code (-1 when it
# ran past LimitMs and was stopped), standard output and standard error.
function Invoke-Hidden([string]$File, [string]$Arguments, [hashtable]$Environment) {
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
    foreach ($name in $Environment.Keys) { $info.EnvironmentVariables[$name] = $Environment[$name] }
    $process = [Diagnostics.Process]::Start($info)
    $process.StandardInput.Close()
    $out = $process.StandardOutput.ReadToEndAsync()
    $err = $process.StandardError.ReadToEndAsync()
    $code = -1
    if ($process.WaitForExit($LimitMs)) {
        $process.WaitForExit()
        $code = $process.ExitCode
    } else {
        Write-Host "STOPPED: $File ran longer than $LimitMs ms"
        & taskkill.exe /T /F /PID $process.Id 2>&1 | Out-Null
        [void]$process.WaitForExit(5000)
    }
    if (-not [Threading.Tasks.Task]::WaitAll(@($out, $err), 10000)) { return @{ Exit = -1; Out = ''; Err = 'its pipes stayed open' } }
    return @{ Exit = $code; Out = $out.Result; Err = $err.Result }
}

$failed = 0
foreach ($name in $Names) {
    $temp = Join-Path $Root $name
    New-Item -ItemType Directory -Path $temp | Out-Null
    $exe = Join-Path $Root 'Program.exe'
    if (Test-Path -LiteralPath $exe) { Remove-Item -LiteralPath $exe -Force }
    $clock = [Diagnostics.Stopwatch]::StartNew()
    $result = Invoke-Hidden $Compiler ('"' + $source + '" "' + $exe + '"') @{ TEMP = $temp; TMP = $temp }
    $problems = @()
    if ($result.Exit -ne 0) { $problems += "the compiler gave exit code $($result.Exit)" }
    if (($result.Err + $result.Out).Trim() -ne '') { $problems += ('the compiler said: ' + ($result.Err + $result.Out).Trim()) }
    if ($result.Exit -eq 0) {
        if (-not (Test-Path -LiteralPath $exe)) {
            $problems += 'no program was made'
        } else {
            $ran = Invoke-Hidden $exe '' @{}
            if (($ran.Exit -ne 0) -or ($ran.Out.Trim() -ne $Text)) { $problems += "the program gave exit code $($ran.Exit) and printed '$($ran.Out.Trim())'" }
        }
    }
    $left = @(Get-ChildItem -LiteralPath $temp -Force | ForEach-Object { $_.Name })
    if ($left.Count -gt 0) { $problems += ('left in the temporary folder: ' + ($left -join ', ')) }
    Write-Host ("  TEMP ending in '{0}': {1} ms" -f $name, $clock.ElapsedMilliseconds)
    if ($problems.Count -gt 0) {
        $failed++
        Write-Host ("FAIL (TEMP ending in '{0}'): {1}" -f $name, ($problems -join '; '))
    }
}

for ($try = 1; $try -le 20 -and (Test-Path -LiteralPath $Root); $try++) {
    try { Remove-Item -LiteralPath $Root -Recurse -Force } catch { Start-Sleep -Milliseconds 500 }
}
if (Test-Path -LiteralPath $Root) { Write-Host "Note: the work folder $Root could not be removed within 10 s" }

Write-Host ("{0} of {1} folders passed" -f ($Names.Count - $failed), $Names.Count)
if ($failed -gt 0) { exit 1 }
exit 0
