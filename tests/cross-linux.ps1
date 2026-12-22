# Tests programs made for Linux on this PC: every case that runs its made program is compiled here with
# -target linux, the programs run in a Linux VM (VirtualBox guestcontrol), and what they did is compared with
# what the case expects. A step before the Linux test scripts (WORKPLAN T36 part 3), which run the compiler
# itself on Linux.
#
# Usage: powershell -NoProfile -File tests/cross-linux.ps1 -Compiler <path to ube.com> -Vm <VM name> -User <account>
#        -Password <password> [-Only <name, may use * and ?>] [-Jobs <n>] [-Work <folder>] [-Locale <name>]
# The programs run with LANG and LC_ALL set to -Locale (default da_DK.UTF-8; when the VM lacks it or a locale the cases
# compare text by, they are made in
# the run's folder with localedef and LOCPATH, no install needed),
# because the expected outputs were made on a PC with Danish regional settings.
# The password is only passed on to VBoxManage; it is never written anywhere. The VM needs bash, tar, timeout
# and xargs (Linux Mint has them). Each run uses a new folder in the account's home folder (ube-cross-<id>).
# Cases left out: those whose compile must fail, with a library, LLVM, output or arguments of their own, run on
# console-host.exe (program-console), in a Job Object (program-memory-limit), made from a repeated prefix
# (source-prefix), or with an input that stays open (program-input-open). program-imports and
# program-subsystem are Windows' and not checked.
# Linux's differences (LANGUAGE.md "Linux") are counted apart from failures: an exit code is 8 bits there,
# and a line ends in LF, so an output or file that differs from the expected only in CR LF is counted as such.
# The report (every failure) is written to <work folder>\report.txt. Exit code: 0 when nothing failed.
param(
    [Parameter(Mandatory = $true)][string]$Compiler,
    [Parameter(Mandatory = $true)][string]$Vm,
    [Parameter(Mandatory = $true)][string]$User,
    [Parameter(Mandatory = $true)][string]$Password,
    [string]$Only = '',
    [int]$Jobs = 20,
    [string]$Work = '',
    [string]$Locale = 'da_DK.UTF-8'   # the cases' expected outputs are the owner's PC's: Danish regional settings
)
$ErrorActionPreference = 'Stop'
$Root = Split-Path -Parent $PSScriptRoot
$CasesFolder = Join-Path $Root 'tests\cases'
$VBox = Join-Path $env:ProgramFiles 'Oracle\VirtualBox\VBoxManage.exe'
$Tar = Join-Path $env:SystemRoot 'System32\tar.exe'
$Id = [guid]::NewGuid().ToString('N').Substring(0, 12)
$GuestFolder = '/home/' + $User + '/ube-cross-' + $Id
$Lf = [string][char]10

function Read-Case([string]$Path) {
    $case = @{ 'program-file' = @() }
    foreach ($line in [IO.File]::ReadAllLines($Path, [Text.Encoding]::UTF8)) {
        $text = $line.Trim()
        if ($text -eq '' -or $text.StartsWith('#')) { continue }
        $at = $text.IndexOf('=')
        if ($at -lt 1) { continue }
        $key = $text.Substring(0, $at).Trim()
        $value = $text.Substring($at + 1).Trim()
        if ($key -eq 'program-file') { $case[$key] += $value } elseif ($key -ne 'message') { $case[$key] = $value }
    }
    return $case
}

function Get-Value($Case, [string]$Key, [string]$Default) {
    if ($Case.ContainsKey($Key)) { return [string]$Case[$Key] }
    return $Default
}

# Runs VBoxManage guestcontrol with the account's password; what it writes to standard error (tar's warnings)
# is no failure, only its exit code is.
function Invoke-VBox([string]$What, [string[]]$Arguments) {
    $ErrorActionPreference = 'Continue'
    $output = & $VBox guestcontrol $Vm @Arguments 2>&1 | ForEach-Object { "$_" }
    if ($LASTEXITCODE -ne 0) { throw "$What failed ($LASTEXITCODE): $($output -join "`n")" }
    return $output
}

function Invoke-Guest([string]$Script) {
    return Invoke-VBox 'guest command' @('run', '--username', $User, '--password', $Password, '--exe', '/bin/bash', '--wait-stdout', '--wait-stderr', '--', '-c', $Script)
}

function Write-Lf([string]$Path, [string]$Text) {
    [IO.File]::WriteAllBytes($Path, [Text.Encoding]::UTF8.GetBytes($Text.Replace("`r`n", $Lf)))
}

# The same bytes, or the same once every CR LF of the expected is LF.
function Compare-Bytes([byte[]]$Got, [byte[]]$Want) {
    $gotText = [Convert]::ToBase64String($Got)
    if ($gotText -eq [Convert]::ToBase64String($Want)) { return 'same' }
    $list = New-Object System.Collections.Generic.List[byte]
    for ($i = 0; $i -lt $Want.Length; $i++) {
        if ($Want[$i] -eq 13 -and ($i + 1) -lt $Want.Length -and $Want[$i + 1] -eq 10) { continue }
        $list.Add($Want[$i])
    }
    if ($gotText -eq [Convert]::ToBase64String($list.ToArray())) { return 'lf' }
    return 'differs'
}

# The work folder: a copy of the compiler with the repository's library one folder up (as the runner has it).
if ($Work -eq '') { $Work = Join-Path ([IO.Path]::GetTempPath()) ('ube-cross-' + $Id) }
if (Test-Path -LiteralPath $Work) { throw "the work folder is there already: $Work" }
$Bundle = Join-Path $Work 'bundle'
New-Item -ItemType Directory (Join-Path $Work 'ube') | Out-Null
New-Item -ItemType Directory (Join-Path $Work 'log') | Out-Null
New-Item -ItemType Directory $Bundle | Out-Null
# Named as the given compiler (ube.com or ube.exe).
$UbeCopy = Join-Path $Work ('ube\ube' + [IO.Path]::GetExtension($Compiler))
Copy-Item -LiteralPath $Compiler -Destination $UbeCopy
Copy-Item -LiteralPath (Join-Path $Root 'std-lib') -Destination (Join-Path $Work 'std-lib') -Recurse

# The cases to run.
$selected = New-Object System.Collections.ArrayList
$skipped = 0
foreach ($folder in (Get-ChildItem -LiteralPath $CasesFolder -Directory | Sort-Object Name)) {
    if ($Only -ne '' -and $folder.Name -notlike $Only) { continue }
    $caseFile = Join-Path $folder.FullName 'case.txt'
    if (-not (Test-Path -LiteralPath $caseFile)) { continue }
    $case = Read-Case $caseFile
    if (-not $case.ContainsKey('program-exit')) { continue }
    $leftOut = ((Get-Value $case 'compiler-exit' '0') -ne '0') -or ((Get-Value $case 'library' 'repository') -ne 'repository') -or
        ((Get-Value $case 'library-place' 'up') -ne 'up') -or ((Get-Value $case 'llvm' 'system') -ne 'system') -or
        ((Get-Value $case 'output' 'new') -ne 'new') -or ((Get-Value $case 'arguments' '{source} {output}') -ne '{source} {output}') -or
        ((Get-Value $case 'program-console' 'no') -eq 'yes') -or ((Get-Value $case 'program-input-open' 'no') -eq 'yes') -or
        $case.ContainsKey('program-memory-limit') -or $case.ContainsKey('source-prefix')
    if ($leftOut) { $skipped++; continue }
    [void]$selected.Add(@{ Name = $folder.Name; Folder = $folder.FullName; Case = $case })
}
Write-Output "$($selected.Count) cases to run on Linux; $skipped left out."

# Compile them, Jobs at a time, each in its own folder of the bundle with a copy of every file of the case, and
# the files the VM's script reads: input (standard input), arguments (the program's command line, as bash reads
# it) and closed (standard output is a pipe whose reader has gone).
$started = [Diagnostics.Stopwatch]::StartNew()
$running = New-Object System.Collections.ArrayList
foreach ($item in $selected) {
    $dir = Join-Path $Bundle $item.Name
    New-Item -ItemType Directory $dir | Out-Null
    foreach ($file in (Get-ChildItem -LiteralPath $item.Folder -Recurse -File)) {
        $relative = $file.FullName.Substring($item.Folder.Length + 1)
        if ($relative -eq 'case.txt') { continue }
        $target = Join-Path $dir $relative
        $parent = Split-Path -Parent $target
        if (-not (Test-Path -LiteralPath $parent)) { New-Item -ItemType Directory $parent | Out-Null }
        Copy-Item -LiteralPath $file.FullName -Destination $target
    }
    $case = $item.Case
    $inputBytes = [byte[]]@()
    if ($case.ContainsKey('program-input')) { $inputBytes = [IO.File]::ReadAllBytes((Join-Path $item.Folder $case['program-input'])) }
    [IO.File]::WriteAllBytes((Join-Path $dir 'ube-input'), $inputBytes)
    Write-Lf (Join-Path $dir 'ube-arguments') (Get-Value $case 'program-arguments' '')
    if ((Get-Value $case 'program-output-closed' 'no') -eq 'yes') { Write-Lf (Join-Path $dir 'ube-closed') 'yes' }
    $source = Join-Path $dir (Get-Value $case 'source' 'Program.bas')
    while ($running.Count -ge $Jobs) {
        Start-Sleep -Milliseconds 20
        foreach ($entry in @($running)) { if ($entry.Process.HasExited) { $running.Remove($entry) } }
    }
    $item.Err = Join-Path $Work ('log\' + $item.Name + '.err')
    $item.Process = Start-Process -FilePath $UbeCopy -ArgumentList ('"' + $source + '" "' + (Join-Path $dir 'program') + '" -target linux') `
        -NoNewWindow -PassThru -RedirectStandardError $item.Err -RedirectStandardOutput (Join-Path $Work ('log\' + $item.Name + '.out'))
    $null = $item.Process.Handle
    [void]$running.Add($item)
}
foreach ($item in $selected) { $item.Process.WaitForExit() }
$compiled = 0
foreach ($item in $selected) { if ($item.Process.ExitCode -eq 0) { $compiled++ } }
Write-Output "Compiled $compiled of $($selected.Count) in $([int]$started.Elapsed.TotalSeconds) s."

# The VM's script: each case's program runs in its own folder with at most 10 s, 4 at a time; its standard
# output and exit code go to ube-out and ube-exit there.
$runOne = @'
#!/bin/bash
cd "$1" || exit 0
[ -f program ] || exit 0
chmod +x program
eval "set -- $(cat ube-arguments)"
export LANG=UBE_LOCALE LC_ALL=UBE_LOCALE
started=$(date +%s%N)
if [ -f ube-closed ]; then
  timeout -s KILL 10 ./program "$@" < ube-input 2>/dev/null | true
  echo "${PIPESTATUS[0]}" > ube-exit
  : > ube-out
else
  timeout -s KILL 10 ./program "$@" < ube-input > ube-out 2>/dev/null
  echo "$?" > ube-exit
fi
# A program the time limit stopped (its exit code alone cannot tell: a program may end with 137 itself).
[ $(( ($(date +%s%N) - started) / 1000000 )) -ge 9900 ] && : > ube-stopped
'@
$runOne = $runOne.Replace('UBE_LOCALE', $Locale)
Write-Lf (Join-Path $Bundle 'ube-run-one.sh') $runOne
Write-Lf (Join-Path $Bundle 'ube-cases') ((($selected | ForEach-Object { $_.Name }) -join $Lf) + $Lf)

$tarFile = Join-Path $Work 'bundle.tar'
& $Tar -cf $tarFile -C $Bundle .
if ($LASTEXITCODE -ne 0) { throw 'tar failed' }
$null = Invoke-Guest "mkdir -p '$GuestFolder'"
$null = Invoke-VBox 'copyto' @('copyto', '--username', $User, '--password', $Password, '--target-directory', ($GuestFolder + '/'), $tarFile.Replace('\', '/'))
$started.Restart()
# The locales the programs need: -Locale, and those of the Windows locale IDs the cases compare text by (StrComp with
# a compare value of 3, 7, &H406, &H407, &H409, &H40F or 1033 sorts by that ID's locale, LocaleNames.bas). When one is missing
# (locale writes a warning for it), all of them are made in the run's folder from glibc's own definitions (localedef:
# no install, no sudo); the programs find them through LOCPATH, which hides the VM's own.
$needed = @($Locale, 'en_US.UTF-8', 'de_DE.UTF-8', 'ca_ES.UTF-8', 'da_DK.UTF-8', 'is_IS.UTF-8', 'tk_TM.UTF-8')
$checks = @()
$makes = @()
foreach ($one in $needed) {
    $base = $one.Split('.')[0]
    $charset = 'UTF-8'
    if ($one.Contains('.')) { $charset = $one.Substring($one.IndexOf('.') + 1) }
    $checks += "LC_ALL='$one' locale 2>&1 >/dev/null | grep -q ."
    $makes += "localedef -i '$base' -f '$charset' '$GuestFolder/locale/$one' >/dev/null 2>&1"
}
# (No double quotes in it: PowerShell 5.1 passes them to VBoxManage badly.)
$makeLocale = "if " + ($checks -join ' || ') + " ; then mkdir -p '$GuestFolder/locale' && " +
    ($makes -join ' && ') + " && export LOCPATH='$GuestFolder/locale'; fi; "
$null = Invoke-Guest ($makeLocale + "cd '$GuestFolder' && mkdir run && tar -m -xf bundle.tar -C run && cd run && xargs -P 4 -n 1 -a ube-cases bash ube-run-one.sh; " +
    "tar --exclude=./*/program -cf ../back.tar .")
Write-Output "Ran in the VM in $([int]$started.Elapsed.TotalSeconds) s."
$backFolder = Join-Path $Work 'back'
New-Item -ItemType Directory $backFolder | Out-Null
$null = Invoke-VBox 'copyfrom' @('copyfrom', '--username', $User, '--password', $Password, '--target-directory', ($Work.Replace('\', '/') + '/'), ($GuestFolder + '/back.tar'))
& $Tar -xf (Join-Path $Work 'back.tar') -C $backFolder
if ($LASTEXITCODE -ne 0) { throw 'tar -x failed' }

# Compare.
$passed = 0
$linuxOnly = 0
$exitWrapped = 0
$lineEnds = 0
$report = New-Object System.Collections.ArrayList
foreach ($item in $selected) {
    $case = $item.Case
    $reasons = New-Object System.Collections.ArrayList
    $notes = New-Object System.Collections.ArrayList
    $dir = Join-Path $backFolder $item.Name
    if ($item.Process.ExitCode -ne 0) {
        $err = ''
        if (Test-Path -LiteralPath $item.Err) { $err = [IO.File]::ReadAllText($item.Err).Trim() }
        [void]$reasons.Add("compiler exit code $($item.Process.ExitCode): $err")
    } elseif (-not (Test-Path -LiteralPath (Join-Path $dir 'ube-exit'))) {
        [void]$reasons.Add('the program did not run')
    } else {
        $exit = [int]([IO.File]::ReadAllText((Join-Path $dir 'ube-exit')).Trim())
        $want = [long]$case['program-exit']
        if (Test-Path -LiteralPath (Join-Path $dir 'ube-stopped')) {
            [void]$reasons.Add('stopped after 10 s')
        } elseif ($exit -ne $want) {
            if ($exit -eq ($want -band 255)) { [void]$notes.Add('exit') } else { [void]$reasons.Add("exit code $exit, expected $want") }
        }
        $out = [IO.File]::ReadAllBytes((Join-Path $dir 'ube-out'))
        if ($case.ContainsKey('program-output')) {
            $result = Compare-Bytes $out ([IO.File]::ReadAllBytes((Join-Path $item.Folder $case['program-output'])))
            if ($result -eq 'lf') { [void]$notes.Add('lf') }
            if ($result -eq 'differs') { [void]$reasons.Add("output differs: '" + [Text.Encoding]::UTF8.GetString($out) + "'") }
        } elseif ($case.ContainsKey('program-output-length')) {
            if ($out.Length -ne [long]$case['program-output-length']) { [void]$reasons.Add("wrote $($out.Length) bytes, expected $($case['program-output-length'])") }
        } elseif ($out.Length -gt 0) {
            [void]$reasons.Add("wrote output: '" + [Text.Encoding]::UTF8.GetString($out) + "'")
        }
        foreach ($spec in $case['program-file']) {
            $parts = $spec.Split(' ', 2)
            $written = Join-Path $dir $parts[0]
            if (-not (Test-Path -LiteralPath $written)) {
                [void]$reasons.Add("wrote no file $($parts[0])")
            } else {
                $result = Compare-Bytes ([IO.File]::ReadAllBytes($written)) ([IO.File]::ReadAllBytes((Join-Path $item.Folder $parts[1].Trim())))
                if ($result -eq 'lf') { [void]$notes.Add('lf') }
                if ($result -eq 'differs') { [void]$reasons.Add("file $($parts[0]) differs from $($parts[1].Trim())") }
            }
        }
    }
    if ($reasons.Count -gt 0) {
        [void]$report.Add("FAIL $($item.Name): " + ($reasons -join ' | '))
    } elseif ($notes.Count -gt 0) {
        $linuxOnly++
        if ($notes -contains 'exit') { $exitWrapped++ }
        if ($notes -contains 'lf') { $lineEnds++ }
        [void]$report.Add("LINUX $($item.Name): " + (($notes | Select-Object -Unique) -join ', '))
    } else {
        $passed++
    }
}
$failed = $selected.Count - $passed - $linuxOnly
$summary = "$passed of $($selected.Count) the same as on Windows; $linuxOnly differ only as Linux does ($exitWrapped exit code in 8 bits, $lineEnds LF line ends); $failed failed. $skipped cases left out."
[IO.File]::WriteAllLines((Join-Path $Work 'report.txt'), [string[]](@($summary) + @($report | Sort-Object)), [Text.Encoding]::UTF8)
Write-Output $summary
Write-Output "Report: $(Join-Path $Work 'report.txt')"
if ($failed -gt 0) { exit 1 }
exit 0
