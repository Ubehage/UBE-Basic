# Runs UBE's test cases and reports every failure, the total and how long the compiler took.
#
# Usage: powershell -NoProfile -File tests/run-tests.ps1 -Compiler <path to ube.com> [-Cases <folder>] [-Only <name, may use * and ?>]
#        [-NeverCrashSeed <n>] [-Jobs <n>]
# After the cases, the never-crash test feeds the compiler damaged input made from a fixed seed (default 1;
# -1 skips it, and -Only skips it too). It counts as one more case. The memory-limit sweep compiles Hello world under
# each commit limit in $MemoryLimits (below the case format), each a case of its own named memory-limits-<MB>: success or
# the memory message, nothing else (tests/memory-limits.sh is its Linux half, which run-tests.sh runs).
# Every compile runs in a job of its own: a process the compiler leaves running is ended and fails the case.
# -Jobs: how many copies of this script run at once, each taking every n-th case and every n-th damaged input
# in a work folder of its own (-Shard and -Shards are what a copy gets); their results are added up. Default:
# the PC's processors, at most 20 (owner, 2026-12-12: "You may use up to 20 processors at once during tests").
# -Jobs 1 runs everything here, one after the other.
#
# Each case is a folder under tests/cases with a case.txt (UTF-8) of "key = value" lines; '#' starts a comment.
#   source         = <file in the case folder> | none | empty | missing | folder | long-name   (default: Program.bas)
#                    A project (.UBE or .vbp) brings every other file of the case folder with it.
#   source-name    = <name the source gets when it is copied for the run>                 (default: its own name)
#   source-prefix  = <file in the case folder> put in front of the source, source-prefix-repeat times
#   source-prefix-numbered = yes   {n} in each copy of the prefix becomes the copy's number (1, 2, ...)
#   source-head    = <file in the case folder> put in front of the repeated prefix, once (a long procedure:
#                    its first lines as the head, a statement as the prefix, its end as the source)
#   source-size    = <bytes> the copied source is made that long (zeros after it; quick, nothing is written)
#   lock-source    = yes     another process holds the source open while the compiler runs
#   lock-library   = <file in the library, as std-lib\<path>>   held open (no sharing) while the compiler runs
#   output         = new | existing | readonly | folder | missing-folder                (default: new)
#   arguments      = <command line>; {source} and {output} become the quoted paths     (default: {source} {output})
#                    {char <n>} becomes the character with the code n (a control character, which a line of case.txt
#                    cannot hold)
#   command-line   = <the compiler's whole command line>, in place of its quoted path and the arguments: {compiler} is
#                    its path, not quoted (the script stops when it holds a space or tab), {source}, {output} and {char <n>}
#                    as in arguments; how Windows' rules for the program's name on the command line are tested (0.0.302);
#                    an empty one is an error in the case (it would run the compiler as without it)
#   compiler-exit  = <exit code the compiler must give>
#   message        = <text that must appear in the compiler's messages>; may be given more than once
#                    ({source} and {output} are the case's paths; {system-text <code> <insert>} is Windows' text
#                    for an error code, in the PC's language, with <insert> for its "%1")
#   no-message     = yes     the compiler must print nothing
#   program-exit   = <exit code the made program must give>; only when compiler-exit is 0
#   program-output = <file in the case folder with the made program's exact standard output>
#   program-output-length = <number of bytes the made program's standard output must have>
#   program-error  = <file in the case folder with the made program's exact standard error> (0.0.300: the message of an
#                    error that ends it); without it the program's standard error must hold no "Run-time error" line
#   program-file   = <file the made program writes> <file in the case folder with its exact bytes>; may be given
#                    more than once. The made program runs in the case's own work folder.
#   program-size-max = <the most bytes the made program may have> (a program that grows without need)
#   program-subsystem = console | windows   the kind of program the made program is (its PE header)
#   program-input  = <file in the case folder whose bytes are the made program's standard input>  (default: none)
#   program-input-open = yes   the made program's standard input is a pipe that stays open (after program-input,
#                    if given) until the program ends, so a read past what was written would wait
#   program-output-closed = yes   the made program's standard output is a pipe whose reading end is closed
#   program-error-closed = yes   the made program has no standard error (a null handle, as a service, the scheduler or a
#                    script that closed it gives) and no standard input; its standard output goes to a file (0.0.300)
#   program-output-missing = yes   the made program has no standard output and no standard input (null handles); its
#                    standard error goes to a file that program-error reads (0.0.300)
#   program-arguments = <text after the program's quoted path on its command line>    (default: none)
#                    {repository} and {case} become the quoted paths of the repository (the folder above tests) and of
#                    the case's folder, for a program that reads the repository's source (import-floor-exists); passed in
#                    every way the program runs (program-console, program-memory-limit, program-error-closed, ...), as on
#                    Linux (cases program-arguments-console, -memory-limit, -error-closed)
#   program-console = yes   the made program runs on a console of its own that has no window (console-host.exe,
#                    made by this script); program-output is then what that console shows: each line up to the
#                    cursor without its trailing spaces, ending in LF. program-input is typed into the console.
#                    The program must be a console program (a project with Console=Yes).
#   program-console-colors = yes   with program-console: the output also shows the colors, as {XX} (console-host.exe)
#   program-imports = <the made program's imports: "dll!function, ...">; "" for none
#   program-imports-known = <export lists under tests/cases, {dll} for the DLL's name>   every function the made program
#                    imports must be a line of the list of its DLL ({dll}: the name in lower case without .dll; a DLL
#                    without a list fails), e.g. import-floor-exists/windows7-{dll}.txt: the program loads on Windows 7
#   program-memory-limit = <MB>  the made program runs in a job that lets it commit at most this much memory,
#                    so running out of memory can be tested without touching the PC's own; its output is not
#                    read then (program-output cannot be used with it). It gets no standard output; its standard
#                    error goes to a file that program-error reads (0.0.300), and program-input is its standard input
#                    when the case has one: a windowed program (no Console=Yes) that shows the console would open a
#                    console window.
#   temp-leftovers = yes   work folders that stopped compilers left in the system's temporary folder are planted
#                    first: the compiler must remove the one of an ended process and keep the others
#   compiler-memory-limit = <MB>  the compiler runs in a job that lets it commit at most this much memory (with
#                    what it starts), so its running out of memory can be tested without touching the PC's own
#   compiler-error-mode = default   the compiler starts with the system's default error mode, not the one this script
#                    sets (SetErrorMode(3), which every program it starts inherits otherwise): as a user starts it, so
#                    that a box of the system the compiler or its tools would show is not hidden by the script's mode
#   compiler-process-limit = <n>  the compiler runs in a job that lets it and what it starts be at most n processes
#                    at once (1: it can start no LLVM tool; CreateProcessW gives ERROR_NOT_ENOUGH_QUOTA, 1816); on Linux,
#                    run-tests.sh sets ulimit -u <n> in the compiler's own shell (the user's processes: 1 starts none)
#   time-limit     = <milliseconds the compiler may take>                              (default: 20000)
#   library        = repository | none | <folder in the case folder>                  (default: repository)
#                    the library the compiler finds: the repository's std-lib folder, none at all, or the
#                    case's own folder (it must hold a UBECore.vbp, and win-lib\UBEWin.vbp)
#   library-place  = up | next      where the library is: one folder up from the compiler, or in its own folder
#                    (default: up, as in the repository)
#   llvm           = system | no-program | none   the LLVM the compiler finds: the PC's, or stand-ins for clang,
#                    lld-link and llvm-dlltool that report success and make nothing (made by this script; the
#                    compiler finds them through ProgramW6432, set for that compile only), or none (ProgramW6432
#                    is an empty folder for that compile)   (default: system); or no-memory: stand-ins that ask for
#                    1 GB of committed stack, so that with compiler-memory-limit Windows cannot start them (made with
#                    the PC's clang and lld-link; on Linux, run-tests.sh lets the compiler start no process instead);
#                    or not-a-program, dll-missing, dll-fails: stand-ins Windows cannot start: text files (CreateProcessW
#                    gives 216), programs that import a DLL that is nowhere (the loader ends them with 0xC0000135), or
#                    one beside them whose DllMain fails (0xC0000142); or commit-limit: programs that import a DLL with 1 GB of
#                    zeroed data, which Windows ends with 0xC000012D in a job of compiler-memory-limit;
#                    run-tests.sh has its own forms (Get-UnstartableLlvm); or error-mode: stand-ins that need only
#                    kernel32, write the error mode they were started with ("error mode 0x00008001") and end with 0
#                    only when it holds SEM_FAILCRITICALERRORS and SEM_NOOPENFILEERRORBOX, else with 1 (Get-ErrorModeLlvm;
#                    Windows only: a Linux case gives its own linux-llvm)
# The compiler runs as a copy in the script's work folder, so the library it finds is the one the case asks for.
# The compiler's messages go to standard error; standard output must stay empty. A program made for a
# case is run hidden. Exit code of this script: 0 when every case passed, 1 otherwise.
param(
    [Parameter(Mandatory = $true)][string]$Compiler,
    [string]$Cases = '',
    [string]$Only = '',
    [int]$NeverCrashSeed = 1,   # -1 skips the never-crash test; it always runs with the full set of cases
    [int]$Jobs = 0,             # 0: the PC's processors, at most 20
    [int]$Shard = -1,           # set only for a copy started by -Jobs: which share it runs (0 to Shards - 1)
    [int]$Shards = 1,
    [switch]$TimedOnly          # with -Shard: only the cases with a time-limit of their own, and no never-crash test
)
# Removes what copies of this script that were stopped left in the system's temporary folder (their work folders
# and result files carry their process's number): only those whose process has ended.
function Remove-LeftTestFiles {
    foreach ($item in (Get-ChildItem -LiteralPath ([IO.Path]::GetTempPath()) -Filter 'ube-tests-*' -ErrorAction SilentlyContinue)) {
        if ($item.Name -notmatch '^ube-tests-(shard-)?(\d+)-[0-9a-f]{32}(\.txt)?$') { continue }
        if (Get-Process -Id ([int]$Matches[2]) -ErrorAction SilentlyContinue) { continue }
        Remove-Item -LiteralPath $item.FullName -Recurse -Force -ErrorAction SilentlyContinue
    }
}
if ($Shard -lt 0) { Remove-LeftTestFiles }
if ($Shard -lt 0 -and $Jobs -le 0) { $Jobs = [Math]::Min(20, [Math]::Max(1, [int]$env:NUMBER_OF_PROCESSORS)) }
if ($Shard -lt 0 -and $Jobs -gt 1) {
    # Starts the copies, waits for all of them and adds up what they report (their SHARD line); their FAIL
    # lines are passed on as they are.
    $script = $MyInvocation.MyCommand.Path
    $compilerPath = (Resolve-Path $Compiler).Path
    $outputs = @(); $processes = @()
    $wall = [Diagnostics.Stopwatch]::StartNew()
    for ($i = 0; $i -lt $Jobs; $i++) {
        $out = Join-Path ([IO.Path]::GetTempPath()) ('ube-tests-shard-' + $PID + '-' + [guid]::NewGuid().ToString('N') + '.txt')
        $arguments = '-NoProfile -ExecutionPolicy Bypass -File "' + $script + '" -Compiler "' + $compilerPath + '" -NeverCrashSeed ' + $NeverCrashSeed + ' -Shard ' + $i + ' -Shards ' + $Jobs
        if ($Cases -ne '') { $arguments += ' -Cases "' + (Resolve-Path $Cases).Path + '"' }
        if ($Only -ne '') { $arguments += ' -Only "' + $Only + '"' }
        $processes += Start-Process -FilePath 'powershell.exe' -ArgumentList $arguments -WindowStyle Hidden -RedirectStandardOutput $out -PassThru
        $outputs += $out
    }
    foreach ($process in $processes) { $process.WaitForExit() }
    # Then the speed tests (cases with a time-limit of their own), alone, so the others do not slow them.
    $out = Join-Path ([IO.Path]::GetTempPath()) ('ube-tests-shard-' + $PID + '-' + [guid]::NewGuid().ToString('N') + '.txt')
    $arguments = '-NoProfile -ExecutionPolicy Bypass -File "' + $script + '" -Compiler "' + $compilerPath + '" -NeverCrashSeed ' + $NeverCrashSeed + ' -Shard 0 -Shards 1 -TimedOnly'
    if ($Cases -ne '') { $arguments += ' -Cases "' + (Resolve-Path $Cases).Path + '"' }
    if ($Only -ne '') { $arguments += ' -Only "' + $Only + '"' }
    $timedProcess = Start-Process -FilePath 'powershell.exe' -ArgumentList $arguments -WindowStyle Hidden -RedirectStandardOutput $out -PassThru
    $timedProcess.WaitForExit()
    $outputs += $out
    $total = 0; $passed = 0; $compilerMs = 0; $slowest = ''; $slowestMs = -1
    $crashCount = 0; $crashFailures = 0; $crashRan = $false; $missing = 0
    foreach ($out in $outputs) {
        $reported = $false
        foreach ($line in [IO.File]::ReadAllLines($out)) {
            if ($line -match '^SHARD (\d+) (\d+) (\d+) (-?\d+) (\d+) (\d+) (\d) (.*)$') {
                $reported = $true
                $total += [int]$Matches[1]; $passed += [int]$Matches[2]; $compilerMs += [long]$Matches[3]
                if ([long]$Matches[4] -gt $slowestMs) { $slowestMs = [long]$Matches[4]; $slowest = $Matches[8] }
                $crashCount += [int]$Matches[5]; $crashFailures += [int]$Matches[6]
                if ($Matches[7] -eq '1') { $crashRan = $true }
            } elseif ($line.Length -gt 0) {
                Write-Output $line
            }
        }
        if (-not $reported) { $missing++ }
        Remove-Item -LiteralPath $out -Force -ErrorAction SilentlyContinue
    }
    if ($missing -gt 0) { Write-Output ("FAIL {0} of {1} copies of the test script reported nothing (they failed or were stopped)." -f $missing, $outputs.Count) }
    if ($crashRan) {
        Write-Output ("Never-crash test (seed {0}): {1} of {2} damaged inputs handled." -f $NeverCrashSeed, ($crashCount - $crashFailures), $crashCount)
        $total++
        if ($crashFailures -eq 0) { $passed++ }
    }
    Write-Output ("{0} of {1} cases passed. Compiler time: {2} ms in all, slowest {3} ({4} ms). {5} copies at once, then the speed tests alone; {6} s in all." -f $passed, $total, $compilerMs, $slowest, $slowestMs, $Jobs, [Math]::Round($wall.Elapsed.TotalSeconds))
    if ($passed -eq $total -and $total -gt 0 -and $missing -eq 0) { exit 0 } else { exit 1 }
}
$neverCrashLine = ''
$ErrorActionPreference = 'Stop'
if ($Cases -eq '') { $Cases = Join-Path (Split-Path -Parent $MyInvocation.MyCommand.Path) 'cases' }
$Utf8 = New-Object System.Text.UTF8Encoding($false)
$Compiler = (Resolve-Path $Compiler).Path
$Work = Join-Path ([IO.Path]::GetTempPath()) ('ube-tests-' + $PID + '-' + [guid]::NewGuid().ToString('N'))

# A program that crashes must never open a window on the desktop: Windows Error Reporting's box is turned off
# for this script (SEM_FAILCRITICALERRORS | SEM_NOGPFAULTERRORBOX), and every program it starts inherits that.
# A crash then shows as a failed case with the crash's exit code.
Add-Type -Namespace UbeTests -Name ErrorMode -MemberDefinition '[DllImport("kernel32.dll")] public static extern uint SetErrorMode(uint mode);'
[void][UbeTests.ErrorMode]::SetErrorMode(3)

# Runs a program hidden in a job of its own that limits the memory it may commit (program-memory-limit; RunCaptured:
# the compiler, compiler-memory-limit, with its arguments and its messages in files; a limit of 0 sets none), and with
# RunCaptured the number of processes in the job (compiler-process-limit; 0 sets none). It
# starts suspended, so the limit holds from its first instruction. Its standard input is the file inputPath (a
# case's program-input), else it has none; its output goes nowhere, its standard error (Run) to a file. Returns its exit code, or $null when it was
# stopped after the time limit.
Add-Type -TypeDefinition @'
using System;
using System.Runtime.InteropServices;
namespace UbeTests {
  public static class Limited {
    // The compiler gets the system's default error mode, not this script's (CREATE_DEFAULT_ERROR_MODE; compiler-error-mode).
    public static bool DefaultErrorMode;
    // The compiler's whole command line (command-line), or null or "" (PowerShell makes $null "") for its quoted path
    // and its arguments.
    public static string CommandLine;
    [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
    struct StartupInfo { public int cb; public IntPtr reserved, desktop, title; public int x, y, xSize, ySize, xChars, yChars, fill, flags; public short show, reserved2; public IntPtr reserved3, input, output, error; }
    [StructLayout(LayoutKind.Sequential)]
    struct ProcessInfo { public IntPtr process, thread; public int processId, threadId; }
    [StructLayout(LayoutKind.Sequential)]
    struct BasicLimits { public long processTime, jobTime; public uint flags; public UIntPtr minimumSet, maximumSet; public uint activeProcesses; public UIntPtr affinity; public uint priority, scheduling; }
    [StructLayout(LayoutKind.Sequential)]
    struct IoCounters { public ulong a, b, c, d, e, f; }
    [StructLayout(LayoutKind.Sequential)]
    struct ExtendedLimits { public BasicLimits basic; public IoCounters io; public UIntPtr processMemory, jobMemory, peakProcess, peakJob; }
    [DllImport("kernel32.dll", SetLastError = true, CharSet = CharSet.Unicode)]
    static extern IntPtr CreateJobObjectW(IntPtr attributes, string name);
    [DllImport("kernel32.dll", SetLastError = true)]
    static extern bool SetInformationJobObject(IntPtr job, int infoClass, ref ExtendedLimits info, int length);
    [DllImport("kernel32.dll", SetLastError = true)]
    static extern bool AssignProcessToJobObject(IntPtr job, IntPtr process);
    [DllImport("kernel32.dll", SetLastError = true, CharSet = CharSet.Unicode)]
    static extern bool CreateProcessW(string application, string commandLine, IntPtr processAttributes, IntPtr threadAttributes, bool inherit, uint flags, IntPtr environment, string folder, ref StartupInfo startup, out ProcessInfo info);
    [DllImport("kernel32.dll")] static extern uint ResumeThread(IntPtr thread);
    [DllImport("kernel32.dll")] static extern uint WaitForSingleObject(IntPtr handle, uint ms);
    [DllImport("kernel32.dll")] static extern bool GetExitCodeProcess(IntPtr process, out int code);
    [DllImport("kernel32.dll")] static extern bool TerminateProcess(IntPtr process, uint code);
    [DllImport("kernel32.dll")] static extern bool CloseHandle(IntPtr handle);
    [DllImport("kernel32.dll")] static extern bool SetHandleInformation(IntPtr handle, uint mask, uint flags);
    [StructLayout(LayoutKind.Sequential)]
    struct BasicAccounting { public long totalUser, totalKernel, thisUser, thisKernel; public uint pageFaults, totalProcesses, activeProcesses, terminated; }
    [DllImport("kernel32.dll", SetLastError = true)]
    static extern bool QueryInformationJobObject(IntPtr job, int infoClass, out BasicAccounting info, int length, IntPtr returned);
    [DllImport("kernel32.dll", SetLastError = true)] static extern bool TerminateJobObject(IntPtr job, uint code);
    // The processes the last RunWith found still running in its job once the program it started had ended or was
    // stopped (programs that program started, such as a hung lld-link): all of them were ended before it returned, so
    // the files they held (the compiler's messages) can be read. 0 when there were none.
    public static int LeftRunning;
    // Their names, with the exit code each had then (259: still running), for the message.
    public static string LeftNames = "";
    // The number of processes in the job, or -1 when Windows does not say (then EndJob ends the job all the same).
    static int ActiveProcesses(IntPtr job) {
      BasicAccounting info;
      if (!QueryInformationJobObject(job, 1, out info, Marshal.SizeOf(typeof(BasicAccounting)), IntPtr.Zero)) return -1;
      return (int)info.activeProcesses;
    }
    [DllImport("kernel32.dll", SetLastError = true)]
    static extern bool QueryInformationJobObject(IntPtr job, int infoClass, [Out] UIntPtr[] list, int length, IntPtr returned);
    [DllImport("kernel32.dll", SetLastError = true)] static extern IntPtr OpenProcess(uint access, bool inherit, uint id);
    [DllImport("kernel32.dll", CharSet = CharSet.Unicode)]
    static extern bool QueryFullProcessImageNameW(IntPtr process, int flags, System.Text.StringBuilder name, ref int size);
    // Ends every process still in the job and waits until each has ended (its process object signalled, so its handles
    // are closed: the job's count of active processes drops earlier, and a file they held could still be in use then;
    // measured: ReadAllBytes failed in 10 of 20 runs). At most 10 s. Returns how many of them the compiler left
    // running: not one that had ended already (the job counts it a moment longer), nor conhost.exe, the console host
    // Windows starts for the compiler and ends by itself (both measured under the memory limit cases, 12 at once).
    // A process counts as running when a wait for it times out (WAIT_TIMEOUT 258), not by its exit code: 259
    // (STILL_ACTIVE) can also be the code a process ended with. The wait is 1 s, not 0: a process that is ending but not
    // yet signalled (its exit code 0 set, its name no longer readable; measured 2026-12-22 after 6 of 8 seed compiles of
    // the memory-limit sweep) is not one the compiler left. The list is asked for again with more room while Windows says it
    // has no room for all (ERROR_MORE_DATA): more than 256 were counted 0 before. A list it gives with success is whole, even
    // with fewer IDs than NumberOfAssignedProcesses: a process on its way out is counted but not listed (measured 2026-12-23,
    // 71 of 7.2 million queries while cmd.exe ended; the test threw "could not be listed" under load); TerminateJobObject
    // and the wait below cover it.
    // Counted=false (the time-limit path: the test ended the compiler, so what it started was cut off, not left) ends
    // them all the same and returns 0. When the job's count cannot be read (ActiveProcesses -1) the job is listed and
    // ended all the same. A listed process that OpenProcess refuses counts as left running, with the reason, unless
    // Windows says it no longer exists (ERROR_INVALID_PARAMETER 87: it ended after the list was made).
    static int EndJob(IntPtr job, bool counted) {
      if (ActiveProcesses(job) == 0) return 0;
      int left = 0;
      // JOBOBJECT_BASIC_PROCESS_ID_LIST (class 3): two 32-bit counts in the first 8 bytes (the processes in the job,
      // and how many IDs are listed), then the process IDs.
      int room = 256;
      UIntPtr[] list = null;
      uint listed = 0;
      bool read = false;
      int error = 0;
      for (int attempt = 0; attempt < 8; attempt++) {
        list = new UIntPtr[1 + room];
        bool ok = QueryInformationJobObject(job, 3, list, list.Length * UIntPtr.Size, IntPtr.Zero);
        uint assigned = (uint)((ulong)list[0] & 0xFFFFFFFF);
        listed = (uint)((ulong)list[0] >> 32);
        if (ok) { read = true; break; }
        error = Marshal.GetLastWin32Error();
        if (error != 234) break;  // ERROR_MORE_DATA
        room = Math.Max(room * 2, (int)assigned + 64);
      }
      if (!read) throw new Exception("the processes in the compiler's job could not be listed (QueryInformationJobObject, error " + error + ")");
      System.Collections.Generic.List<IntPtr> handles = new System.Collections.Generic.List<IntPtr>();
      {
        // One grace second for all of them together, not for each.
        System.Diagnostics.Stopwatch grace = System.Diagnostics.Stopwatch.StartNew();
        for (int i = 0; i < listed && i < room; i++) {
          IntPtr handle = OpenProcess(0x00101000, false, (uint)list[1 + i]);  // SYNCHRONIZE | PROCESS_QUERY_LIMITED_INFORMATION
          if (handle == IntPtr.Zero) {
            int refused = Marshal.GetLastWin32Error();
            if (!counted || refused == 87) continue;
            LeftNames += (LeftNames.Length > 0 ? ", " : "") + "process " + (uint)list[1 + i] + " (OpenProcess refused it, error " + refused + ", so it was not checked or waited for; counted as left running)";
            left++;
            continue;
          }
          handles.Add(handle);
          if (!counted || WaitForSingleObject(handle, (uint)Math.Max(0, 1000 - grace.ElapsedMilliseconds)) != 258) continue;  // ended, or ending
          System.Text.StringBuilder name = new System.Text.StringBuilder(1024);
          int size = name.Capacity;
          bool named = QueryFullProcessImageNameW(handle, 0, name, ref size);
          if (named && System.IO.Path.GetFileName(name.ToString()).Equals("conhost.exe", StringComparison.OrdinalIgnoreCase)) continue;
          int code;
          GetExitCodeProcess(handle, out code);
          LeftNames += (LeftNames.Length > 0 ? ", " : "") + (named ? System.IO.Path.GetFileName(name.ToString()) : "process " + (uint)list[1 + i]) + " (exit code " + code + ")";
          left++;
        }
      }
      try {
        TerminateJobObject(job, 1);
        foreach (IntPtr handle in handles) {
          if (WaitForSingleObject(handle, 10000) != 0) throw new Exception("a process in the compiler's job did not end within 10 s of TerminateJobObject");
        }
        for (int waited = 0; waited < 10000 && ActiveProcesses(job) > 0; waited += 10) System.Threading.Thread.Sleep(10);
        if (ActiveProcesses(job) > 0) throw new Exception("processes in the compiler's job did not end within 10 s of TerminateJobObject");
      } finally { foreach (IntPtr handle in handles) CloseHandle(handle); }
      return left;
    }
    // A made program (program-memory-limit): its standard error is written to the file errPath (0.0.300: the message of an
    // error that ends it, read by program-error; a windowed program with no standard error would show it in a box).
    public static int? Run(string path, string arguments, long limitBytes, int ms, string inputPath, string errPath) {
      System.IO.FileStream input = null;
      if (!string.IsNullOrEmpty(inputPath)) input = System.IO.File.OpenRead(inputPath);  // PowerShell passes $null as ""
      try {
        using (System.IO.FileStream error = System.IO.File.Create(errPath)) {
          return RunWith(path, arguments, limitBytes, 0, ms, input, null, error, null);
        }
      } finally { if (input != null) input.Dispose(); }
    }
    // A made program with no standard error (errorMissing: program-error-closed) or no standard output
    // (program-output-missing), and no standard input: the missing ones are null handles; the other one is written to
    // its file (outPath or errPath).
    public static int? RunMissing(string path, string arguments, int ms, bool errorMissing, string outPath, string errPath) {
      using (System.IO.FileStream output = (errorMissing ? System.IO.File.Create(outPath) : null))
      using (System.IO.FileStream error = (errorMissing ? null : System.IO.File.Create(errPath))) {
        return RunWith(path, arguments, 0, 0, ms, null, output, error, null);
      }
    }
    // The compiler (every compile of a case or of the never-crash test, with or without compiler-memory-limit or
    // compiler-process-limit): its arguments after its quoted path, no standard input, its standard output and error
    // written to the files outPath and errPath, run in folder (null or "", as PowerShell passes $null: the compiler's
    // own folder).
    public static int? RunCaptured(string path, string arguments, long limitBytes, uint processes, int ms, string outPath, string errPath, string folder) {
      using (System.IO.FileStream output = System.IO.File.Create(outPath))
      using (System.IO.FileStream error = System.IO.File.Create(errPath)) {
        return RunWith(path, arguments, limitBytes, processes, ms, null, output, error, folder);
      }
    }
    static IntPtr Inherited(System.IO.FileStream stream) {
      if (stream == null) return IntPtr.Zero;
      IntPtr handle = stream.SafeFileHandle.DangerousGetHandle();
      SetHandleInformation(handle, 1, 1);  // HANDLE_FLAG_INHERIT
      return handle;
    }
    static int? RunWith(string path, string arguments, long limitBytes, uint processes, int ms, System.IO.FileStream input, System.IO.FileStream output, System.IO.FileStream error, string folder) {
      LeftRunning = 0;
      LeftNames = "";
      IntPtr job = CreateJobObjectW(IntPtr.Zero, null);
      if (job == IntPtr.Zero) throw new Exception("CreateJobObject failed: " + Marshal.GetLastWin32Error());
      try {
        ExtendedLimits limits = new ExtendedLimits();
        limits.basic.flags = 0x2000;  // JOB_OBJECT_LIMIT_KILL_ON_JOB_CLOSE
        if (limitBytes > 0) {
          limits.basic.flags |= 0x100;  // JOB_OBJECT_LIMIT_PROCESS_MEMORY
          limits.processMemory = new UIntPtr((ulong)limitBytes);
        }
        if (processes > 0) {
          limits.basic.flags |= 0x8;  // JOB_OBJECT_LIMIT_ACTIVE_PROCESS
          limits.basic.activeProcesses = processes;
        }
        if (!SetInformationJobObject(job, 9, ref limits, Marshal.SizeOf(limits))) throw new Exception("SetInformationJobObject failed: " + Marshal.GetLastWin32Error());
        StartupInfo startup = new StartupInfo();
        startup.cb = Marshal.SizeOf(startup);
        // Hidden (STARTF_USESHOWWINDOW, SW_HIDE): a window the program opens takes it as its first show; so does the console
        // window a windowed program opens (AllocConsole, Console.Show: case error-unhandled-windowed-console-error-to-file)
        // did in the VM UBE Build W11, but on the owner's PC, through Windows Terminal, it shows for a moment (2026-12-24).
        startup.flags = 0x1;
        startup.show = 0;
        bool handles = (input != null || output != null || error != null);
        if (handles) {
          // The files' handles, inheritable, as standard input, output and error (STARTF_USESTDHANDLES).
          startup.flags |= 0x100;
          startup.input = Inherited(input);
          startup.output = Inherited(output);
          startup.error = Inherited(error);
        }
        ProcessInfo info;
        string commandLine = "\"" + path + "\"";
        if (!string.IsNullOrEmpty(arguments)) commandLine += " " + arguments;
        if (!string.IsNullOrEmpty(CommandLine)) commandLine = CommandLine;
        // CREATE_SUSPENDED | CREATE_NO_WINDOW, and CREATE_DEFAULT_ERROR_MODE with DefaultErrorMode
        uint creation = 0x4 | 0x08000000;
        if (DefaultErrorMode) creation |= 0x04000000;
        if (!CreateProcessW(path, commandLine, IntPtr.Zero, IntPtr.Zero, handles, creation, IntPtr.Zero, (string.IsNullOrEmpty(folder) ? System.IO.Path.GetDirectoryName(path) : folder), ref startup, out info)) throw new Exception("CreateProcess failed: " + Marshal.GetLastWin32Error());
        try {
          if (!AssignProcessToJobObject(job, info.process)) { TerminateProcess(info.process, 1); throw new Exception("AssignProcessToJobObject failed: " + Marshal.GetLastWin32Error()); }
          ResumeThread(info.thread);
          if (WaitForSingleObject(info.process, (uint)ms) != 0) {
            // Stopped after the time limit: the program and everything it started (the whole job).
            TerminateProcess(info.process, 1); WaitForSingleObject(info.process, 5000);
            EndJob(job, false);
            return null;
          }
          int code;
          GetExitCodeProcess(info.process, out code);
          // What it started and left running is ended before its output files are read (they would still be open).
          LeftRunning = EndJob(job, true);
          return code;
        } finally { CloseHandle(info.thread); CloseHandle(info.process); }
      } finally { CloseHandle(job); }
    }
  }
}
'@

# Runs a program hidden with a time limit. Returns exit code, standard output, standard error, time and
# whether it was stopped. A stopped program is killed with everything it started.
function Invoke-Hidden([string]$File, [string]$Arguments, [int]$LimitMs, [byte[]]$InputBytes = $null, [bool]$CloseOutput = $false, [bool]$KeepInputOpen = $false, [string]$WorkingDirectory = '') {
    $info = New-Object System.Diagnostics.ProcessStartInfo
    $info.FileName = $File
    $info.Arguments = $Arguments
    if ($WorkingDirectory -ne '') { $info.WorkingDirectory = $WorkingDirectory }
    $info.UseShellExecute = $false
    $info.CreateNoWindow = $true
    $info.RedirectStandardInput = $true
    $info.RedirectStandardOutput = $true
    $info.RedirectStandardError = $true
    if (-not $CloseOutput) { $info.StandardOutputEncoding = $Utf8 }
    $info.StandardErrorEncoding = $Utf8
    $watch = [Diagnostics.Stopwatch]::StartNew()
    $process = [Diagnostics.Process]::Start($info)
    $outBytes = $null
    if ($CloseOutput) {
        $process.StandardOutput.Close()
        $outTask = $null
    } else {
        # Read as bytes, so the length can be checked and the text decoded exactly once.
        $outBytes = New-Object IO.MemoryStream
        $outTask = $process.StandardOutput.BaseStream.CopyToAsync($outBytes)
    }
    if ($null -ne $InputBytes) {
        # Written on its own task, so a program that writes before it reads cannot block it.
        $inTask = $process.StandardInput.BaseStream.WriteAsync($InputBytes, 0, $InputBytes.Length)
        try { $inTask.Wait($LimitMs) | Out-Null } catch { }
        # Sent now, not when the pipe is closed, for a program whose input stays open (program-input-open).
        try { $process.StandardInput.BaseStream.Flush() } catch { }
    }
    if (-not $KeepInputOpen) { try { $process.StandardInput.Close() } catch { } }
    $errTask = $process.StandardError.ReadToEndAsync()
    $stopped = $false
    if (-not $process.WaitForExit($LimitMs)) {
        $stopped = $true
        # taskkill's messages (a child process already gone, or one it could not end) must not stop this
        # script: with 'Stop' they became an exception, and the case was reported as "the test itself failed"
        # instead of as stopped after its time limit (found 2026-12-14, proven 2026-12-15).
        $ErrorActionPreference = 'Continue'
        & taskkill.exe /T /F /PID $process.Id 2>&1 | Out-Null
        $ErrorActionPreference = 'Stop'
        if (-not $process.WaitForExit(5000)) { try { $process.Kill() } catch { } }
    }
    $process.WaitForExit()
    $watch.Stop()
    if ($KeepInputOpen) { try { $process.StandardInput.Close() } catch { } }
    $code = $null
    if (-not $stopped) { $code = $process.ExitCode }
    $out = ''
    $outLength = 0
    if ($null -ne $outTask) {
        $outTask.Wait()
        $outLength = $outBytes.Length
        $out = $Utf8.GetString($outBytes.ToArray())
    }
    return @{ Exit = $code; Out = $out; OutLength = $outLength; Err = $errTask.Result; Ms = $watch.ElapsedMilliseconds; Stopped = $stopped }
}

# The source of console-host.exe (program-console): runs a program on this process's own console, which has no
# window when the script starts it (120 columns wide), with the console as its standard input, output and
# error. Arguments: the program, an input file or "-", and "colors" or nothing. It types the input (UTF-8)
# into the console first (U+E000 to U+E0FF: a key without a character whose scan code is the low byte;
# U+E100 to U+E1FF: a key with only that virtual-key code, such as Shift); then writes what the console shows
# to standard output as UTF-8 (with "colors", "{XX}" in hexadecimal before every character whose colors
# differ from the one before; the first is compared with the console's colors before the program) and exits
# with the program's exit code (250: no console, 251: stopped after 10 seconds).
$ConsoleHostSource = @"
using System;
using System.IO;
using System.Runtime.InteropServices;
using System.Text;

public static class ConsoleHost {
    [StructLayout(LayoutKind.Sequential)] struct SecurityAttributes { public int Length; public IntPtr Descriptor; public int Inherit; }
    [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)] struct StartupInfo {
        public int cb; public string Reserved; public string Desktop; public string Title;
        public int X; public int Y; public int XSize; public int YSize; public int XChars; public int YChars;
        public int Fill; public int Flags; public short ShowWindow; public short Reserved2; public IntPtr Reserved3;
        public IntPtr StdInput; public IntPtr StdOutput; public IntPtr StdError; }
    [StructLayout(LayoutKind.Sequential)] struct ProcessInformation { public IntPtr Process; public IntPtr Thread; public int ProcessId; public int ThreadId; }
    [StructLayout(LayoutKind.Sequential)] struct Coord { public short X; public short Y; }
    [StructLayout(LayoutKind.Sequential)] struct BufferInfo { public Coord Size; public Coord Cursor; public short Attributes; public short Left; public short Top; public short Right; public short Bottom; public Coord MaximumWindow; }
    [StructLayout(LayoutKind.Explicit, CharSet = CharSet.Unicode)] struct InputRecord {
        [FieldOffset(0)] public short EventType; [FieldOffset(4)] public int KeyDown; [FieldOffset(8)] public short RepeatCount;
        [FieldOffset(10)] public short VirtualKey; [FieldOffset(12)] public short ScanCode; [FieldOffset(14)] public char Character;
        [FieldOffset(16)] public int ControlKeys; }

    [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)] static extern IntPtr CreateFileW(string name, uint access, uint share, ref SecurityAttributes security, uint disposition, uint flags, IntPtr template);
    [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)] static extern bool CreateProcessW(string application, StringBuilder commandLine, IntPtr processSecurity, IntPtr threadSecurity, bool inherit, uint flags, IntPtr environment, string directory, ref StartupInfo startup, out ProcessInformation information);
    [DllImport("kernel32.dll")] static extern uint WaitForSingleObject(IntPtr handle, uint milliseconds);
    [DllImport("kernel32.dll")] static extern bool GetExitCodeProcess(IntPtr process, out int code);
    [DllImport("kernel32.dll")] static extern bool TerminateProcess(IntPtr process, int code);
    [DllImport("kernel32.dll")] static extern bool SetConsoleScreenBufferSize(IntPtr output, Coord size);
    [DllImport("kernel32.dll")] static extern bool GetConsoleScreenBufferInfo(IntPtr output, out BufferInfo info);
    [DllImport("kernel32.dll", CharSet = CharSet.Unicode)] static extern bool ReadConsoleOutputCharacterW(IntPtr output, [Out] char[] text, int length, Coord start, out int read);
    [DllImport("kernel32.dll")] static extern bool ReadConsoleOutputAttribute(IntPtr output, [Out] short[] attributes, int length, Coord start, out int read);
    [DllImport("kernel32.dll", CharSet = CharSet.Unicode)] static extern bool WriteConsoleInputW(IntPtr input, InputRecord[] records, int count, out int written);

    public static int Main(string[] arguments) {
        SecurityAttributes security = new SecurityAttributes();
        security.Length = Marshal.SizeOf(typeof(SecurityAttributes));
        security.Inherit = 1;
        IntPtr output = CreateFileW("CONOUT$", 0xC0000000, 3, ref security, 3, 0, IntPtr.Zero);
        IntPtr input = CreateFileW("CONIN$", 0xC0000000, 3, ref security, 3, 0, IntPtr.Zero);
        if (output == new IntPtr(-1) || input == new IntPtr(-1)) { return 250; }
        Coord size = new Coord(); size.X = 120; size.Y = 3000;
        SetConsoleScreenBufferSize(output, size);
        if (arguments.Length > 1 && arguments[1] != "-") {
            string text = new UTF8Encoding(false).GetString(File.ReadAllBytes(arguments[1]));
            InputRecord[] records = new InputRecord[text.Length * 2];
            int count = 0;
            foreach (char c in text) {
                if (c == '\r') { continue; }
                char key = c;
                short virtualKey = 0;
                short scanCode = 0;
                if (c == '\n') { key = '\r'; virtualKey = 13; scanCode = 28; }
                if (c >= '\uE000' && c <= '\uE0FF') { key = '\0'; scanCode = (short)(c - '\uE000'); }
                if (c >= '\uE100' && c <= '\uE1FF') { key = '\0'; virtualKey = (short)(c - '\uE100'); }
                for (int down = 1; down >= 0; down--) {
                    records[count].EventType = 1; records[count].KeyDown = down; records[count].RepeatCount = 1;
                    records[count].VirtualKey = virtualKey; records[count].ScanCode = scanCode; records[count].Character = key; count++;
                }
            }
            int written;
            if (count > 0) { WriteConsoleInputW(input, records, count, out written); }
        }
        StartupInfo startup = new StartupInfo();
        startup.cb = Marshal.SizeOf(typeof(StartupInfo));
        startup.Flags = 0x100;
        startup.StdInput = input; startup.StdOutput = output; startup.StdError = output;
        BufferInfo before;
        GetConsoleScreenBufferInfo(output, out before);
        int current = before.Attributes & 0xFF;
        bool colors = (arguments.Length > 2 && arguments[2] == "colors");
        ProcessInformation information;
        if (!CreateProcessW(null, new StringBuilder("\"" + arguments[0] + "\"" + (arguments.Length > 3 ? " " + new UTF8Encoding(false).GetString(File.ReadAllBytes(arguments[3])) : "")), IntPtr.Zero, IntPtr.Zero, true, 0, IntPtr.Zero, null, ref startup, out information)) { return 252; }
        int exit = 251;
        if (WaitForSingleObject(information.Process, 10000) != 0) { TerminateProcess(information.Process, 251); }
        else { GetExitCodeProcess(information.Process, out exit); }
        BufferInfo info;
        GetConsoleScreenBufferInfo(output, out info);
        int last = info.Cursor.Y;
        if (info.Cursor.X == 0) { last--; }
        StringBuilder shown = new StringBuilder();
        char[] row = new char[info.Size.X];
        for (short y = 0; y <= last; y++) {
            Coord start = new Coord(); start.X = 0; start.Y = y;
            int read;
            ReadConsoleOutputCharacterW(output, row, row.Length, start, out read);
            string line = new string(row, 0, read).TrimEnd(' ');
            if (colors) {
                short[] attributes = new short[row.Length];
                int count;
                ReadConsoleOutputAttribute(output, attributes, attributes.Length, start, out count);
                StringBuilder marked = new StringBuilder();
                for (int x = 0; x < line.Length; x++) {
                    int attribute = attributes[x] & 0xFF;
                    if (attribute != current) { marked.Append("{" + attribute.ToString("X2") + "}"); current = attribute; }
                    marked.Append(line[x]);
                }
                line = marked.ToString();
            }
            shown.Append(line).Append('\n');
        }
        byte[] bytes = new UTF8Encoding(false).GetBytes(shown.ToString());
        using (Stream stdout = Console.OpenStandardOutput()) { stdout.Write(bytes, 0, bytes.Length); }
        return exit;
    }
}
"@

# Makes console-host.exe in the work folder the first time a case needs it; returns its path.
function Get-ConsoleHost {
    $path = Join-Path $Work 'console-host.exe'
    if (-not (Test-Path -LiteralPath $path)) {
        Add-Type -TypeDefinition $ConsoleHostSource -Language CSharp -OutputAssembly $path -OutputType ConsoleApplication
    }
    return $path
}

# Makes stand-ins for LLVM's tools in the work folder the first time a case needs them (llvm = no-program): each
# ends at once with exit code 0 and makes nothing. Returns the folder to give as ProgramW6432 (LLVM\bin inside).
function Get-NoProgramLlvm {
    $base = Join-Path $Work 'no-program-llvm'
    $bin = Join-Path $base 'LLVM\bin'
    if (-not (Test-Path -LiteralPath (Join-Path $bin 'llvm-dlltool.exe'))) {
        New-Item -ItemType Directory $bin -Force | Out-Null
        $tool = Join-Path $bin 'clang.exe'
        Add-Type -TypeDefinition 'public static class StandIn { public static int Main() { return 0; } }' -Language CSharp -OutputAssembly $tool -OutputType ConsoleApplication
        Copy-Item -LiteralPath $tool -Destination (Join-Path $bin 'lld-link.exe')
        Copy-Item -LiteralPath $tool -Destination (Join-Path $bin 'llvm-dlltool.exe')
    }
    return $base
}

# Makes stand-ins for LLVM's tools the first time a case needs them (llvm = no-memory): programs whose first thread
# asks for 1 GB of committed stack (lld-link /STACK), made with the PC's clang and lld-link, so that in a job of
# compiler-memory-limit Windows cannot start them: CreateProcessW fails with ERROR_COMMITMENT_LIMIT (1455; measured
# 2026-12-22 in a job of 400 MB). Returns the folder to give as ProgramW6432 (LLVM\bin inside).
function Get-NoMemoryLlvm {
    $base = Join-Path $Work 'no-memory-llvm'
    $bin = Join-Path $base 'LLVM\bin'
    if (-not (Test-Path -LiteralPath (Join-Path $bin 'llvm-dlltool.exe'))) {
        New-Item -ItemType Directory $bin -Force | Out-Null
        $llvm = Join-Path $env:ProgramW6432 'LLVM\bin'
        $c = Join-Path $base 'stand-in.c'
        $obj = Join-Path $base 'stand-in.obj'
        $tool = Join-Path $bin 'clang.exe'
        [IO.File]::WriteAllText($c, "int start(void) { return 0; }`n")
        & (Join-Path $llvm 'clang.exe') -c -O2 --target=x86_64-pc-windows-msvc $c -o $obj 2>&1 | Out-Null
        & (Join-Path $llvm 'lld-link.exe') /ENTRY:start /SUBSYSTEM:CONSOLE /NODEFAULTLIB /STACK:0x60000000,0x40000000 $obj ('/OUT:' + $tool) 2>&1 | Out-Null
        if (-not (Test-Path -LiteralPath $tool)) { throw 'llvm = no-memory: the stand-in could not be made with the PC''s clang and lld-link' }
        Copy-Item -LiteralPath $tool -Destination (Join-Path $bin 'lld-link.exe')
        Copy-Item -LiteralPath $tool -Destination (Join-Path $bin 'llvm-dlltool.exe')
    }
    return $base
}

# Makes stand-ins for LLVM's tools that Windows cannot start, the first time a case needs them (fix round 6 of 0.0.298):
# llvm = not-a-program: text files named clang.exe, lld-link.exe and llvm-dlltool.exe (CreateProcessW fails with
# ERROR_EXE_MACHINE_TYPE_MISMATCH, 216, measured on Windows 11); llvm = dll-missing: programs that import a function of ube-missing.dll, which is nowhere
# (Windows' loader ends them with STATUS_DLL_NOT_FOUND, 0xC0000135); llvm = dll-fails: programs that import a function
# of ube-fails.dll beside them, whose DllMain returns FALSE (the loader ends them with STATUS_DLL_INIT_FAILED,
# 0xC0000142); llvm = commit-limit (fix round 7): programs that import a function of ube-big.dll beside them, which has 1 GB
# of zeroed data, so that in a job of compiler-memory-limit the loader cannot commit it and Windows ends them with
# STATUS_COMMITMENT_LIMIT (0xC000012D; measured 2026-12-23 with 128 MB of such data in jobs of 20-100 MB, as real tools in jobs of 3-4
# MB).
# The programs are made with the PC's clang, lld-link and llvm-dlltool. The script's SetErrorMode(3),
# which its children inherit, keeps the loader from showing a box. Returns the folder to give as ProgramW6432.
function Get-UnstartableLlvm([string]$Kind) {
    $base = Join-Path $Work ($Kind + '-llvm')
    $bin = Join-Path $base 'LLVM\bin'
    if (-not (Test-Path -LiteralPath (Join-Path $bin 'llvm-dlltool.exe'))) {
        New-Item -ItemType Directory $bin -Force | Out-Null
        $tool = Join-Path $bin 'clang.exe'
        if ($Kind -eq 'not-a-program') {
            [IO.File]::WriteAllText($tool, "This is a text file, not a program.`r`n")
        } else {
            $llvm = Join-Path $env:ProgramW6432 'LLVM\bin'
            $dll = 'ube-missing'
            if ($Kind -eq 'commit-limit') {
                $dll = 'ube-big'
                $dc = Join-Path $base 'ube-big.c'
                $dobj = Join-Path $base 'ube-big.obj'
                [IO.File]::WriteAllText($dc, "char ube_big[0x40000000];`nint ube_dll_function(void) { return ube_big[1]; }`nint DllMain(void *Module, unsigned Reason, void *Reserved) { return 1; }`n")
                & (Join-Path $llvm 'clang.exe') -c -O2 --target=x86_64-pc-windows-msvc $dc -o $dobj 2>&1 | Out-Null
                & (Join-Path $llvm 'lld-link.exe') /DLL /ENTRY:DllMain /NODEFAULTLIB /EXPORT:ube_dll_function $dobj ('/OUT:' + (Join-Path $bin 'ube-big.dll')) ('/IMPLIB:' + (Join-Path $base 'ube-dll.lib')) 2>&1 | Out-Null
            } elseif ($Kind -eq 'dll-fails') {
                $dll = 'ube-fails'
                $dc = Join-Path $base 'ube-fails.c'
                $dobj = Join-Path $base 'ube-fails.obj'
                [IO.File]::WriteAllText($dc, "int ube_dll_function(void) { return 0; }`nint DllMain(void *Module, unsigned Reason, void *Reserved) { return 0; }`n")
                & (Join-Path $llvm 'clang.exe') -c -O2 --target=x86_64-pc-windows-msvc $dc -o $dobj 2>&1 | Out-Null
                & (Join-Path $llvm 'lld-link.exe') /DLL /ENTRY:DllMain /NODEFAULTLIB /EXPORT:ube_dll_function $dobj ('/OUT:' + (Join-Path $bin 'ube-fails.dll')) ('/IMPLIB:' + (Join-Path $base 'ube-dll.lib')) 2>&1 | Out-Null
            } else {
                $def = Join-Path $base 'ube-missing.def'
                [IO.File]::WriteAllText($def, "LIBRARY ube-missing.dll`nEXPORTS`nube_dll_function`n")
                & (Join-Path $llvm 'llvm-dlltool.exe') -m i386:x86-64 -d $def -l (Join-Path $base 'ube-dll.lib') 2>&1 | Out-Null
            }
            $c = Join-Path $base 'stand-in.c'
            $obj = Join-Path $base 'stand-in.obj'
            [IO.File]::WriteAllText($c, "int ube_dll_function(void);`nint start(void) { return ube_dll_function(); }`n")
            & (Join-Path $llvm 'clang.exe') -c -O2 --target=x86_64-pc-windows-msvc $c -o $obj 2>&1 | Out-Null
            & (Join-Path $llvm 'lld-link.exe') /ENTRY:start /SUBSYSTEM:CONSOLE /NODEFAULTLIB $obj (Join-Path $base 'ube-dll.lib') ('/OUT:' + $tool) 2>&1 | Out-Null
            if (-not (Test-Path -LiteralPath $tool)) { throw "llvm = ${Kind}: the stand-in could not be made with the PC's clang and lld-link ($dll)" }
        }
        Copy-Item -LiteralPath $tool -Destination (Join-Path $bin 'lld-link.exe')
        Copy-Item -LiteralPath $tool -Destination (Join-Path $bin 'llvm-dlltool.exe')
    }
    return $base
}

# Makes stand-ins for LLVM's tools that report the error mode they were started with, the first time a case needs them
# (llvm = error-mode, fix round 8 of 0.0.298): programs that import only kernel32's GetErrorMode, GetStdHandle,
# WriteFile and ExitProcess, which every Windows has, so the loader has nothing to show a box for whatever the mode is.
# Each writes "error mode 0x<8 hex digits>" to its standard output and ends with 0 when the mode holds
# SEM_FAILCRITICALERRORS (1) and SEM_NOOPENFILEERRORBOX (0x8000), else with 1: a compile that passes on the mode it
# set gets as far as "reported success, but the program it was to make is not there". Made with the PC's clang,
# lld-link and llvm-dlltool. Returns the folder to give as ProgramW6432.
function Get-ErrorModeLlvm {
    $base = Join-Path $Work 'error-mode-llvm'
    $bin = Join-Path $base 'LLVM\bin'
    if (-not (Test-Path -LiteralPath (Join-Path $bin 'llvm-dlltool.exe'))) {
        New-Item -ItemType Directory $bin -Force | Out-Null
        $tool = Join-Path $bin 'clang.exe'
        $llvm = Join-Path $env:ProgramW6432 'LLVM\bin'
        $def = Join-Path $base 'kernel32.def'
        $lib = Join-Path $base 'kernel32.lib'
        [IO.File]::WriteAllText($def, "LIBRARY kernel32.dll`nEXPORTS`nGetErrorMode`nGetStdHandle`nWriteFile`nExitProcess`n")
        & (Join-Path $llvm 'llvm-dlltool.exe') -m i386:x86-64 -d $def -l $lib 2>&1 | Out-Null
        $c = Join-Path $base 'stand-in.c'
        $obj = Join-Path $base 'stand-in.obj'
        [IO.File]::WriteAllText($c, (@(
            'unsigned GetErrorMode(void);',
            'void *GetStdHandle(unsigned Which);',
            'int WriteFile(void *File, const void *Bytes, unsigned Count, unsigned *Written, void *Overlapped);',
            'void ExitProcess(unsigned Code);',
            'static char Text[] = "error mode 0x00000000\r\n";',
            'static const char Digits[] = "0123456789abcdef";',
            'void start(void) {',
            '  unsigned Mode = GetErrorMode();',
            '  unsigned Written = 0;',
            '  int At;',
            '  for (At = 0; At < 8; At++) Text[20 - At] = Digits[(Mode >> (4 * At)) & 15];',
            '  WriteFile(GetStdHandle((unsigned)-11), Text, 23, &Written, 0);',
            '  ExitProcess(((Mode & 0x8001) == 0x8001) ? 0 : 1);',
            '}') -join "`n") + "`n")
        & (Join-Path $llvm 'clang.exe') -c -O2 --target=x86_64-pc-windows-msvc $c -o $obj 2>&1 | Out-Null
        & (Join-Path $llvm 'lld-link.exe') /ENTRY:start /SUBSYSTEM:CONSOLE /NODEFAULTLIB $obj $lib ('/OUT:' + $tool) 2>&1 | Out-Null
        if (-not (Test-Path -LiteralPath $tool)) { throw 'llvm = error-mode: the stand-in could not be made with the PC''s clang, lld-link and llvm-dlltool' }
        Copy-Item -LiteralPath $tool -Destination (Join-Path $bin 'lld-link.exe')
        Copy-Item -LiteralPath $tool -Destination (Join-Path $bin 'llvm-dlltool.exe')
    }
    return $base
}

# Returns a program's imports as "dll!function, ..." in the order the file lists them (llvm-readobj).
function Get-Imports([string]$Program) {
    $readobj = Join-Path $env:ProgramW6432 'LLVM\bin\llvm-readobj.exe'
    $list = New-Object System.Collections.ArrayList
    $dll = ''
    foreach ($line in (& $readobj --coff-imports $Program)) {
        if ($line -match '^\s*Name:\s*(\S+)') { $dll = $Matches[1] }
        elseif ($line -match '^\s*Symbol:\s*(\S+)') { [void]$list.Add($dll + '!' + $Matches[1]) }
    }
    return ($list -join ', ')
}

# Returns a reason for each function a program imports that is not in the export list of its DLL: the file Pattern names
# under the cases' folder, {dll} the DLL's name in lower case without .dll (program-imports-known); one for a DLL with
# no list, and one when the program imports nothing (no import table read).
function Get-UnknownImports([string]$Program, [string]$CasesFolder, [string]$Pattern) {
    $reasons = New-Object System.Collections.ArrayList
    $lists = @{}
    $imports = @((Get-Imports $Program) -split ', ' | Where-Object { $_ -ne '' })
    if ($imports.Count -eq 0) { [void]$reasons.Add('program-imports-known: the made program imports nothing'); return $reasons }
    foreach ($import in $imports) {
        $dll = $import.Substring(0, $import.IndexOf('!')).ToLowerInvariant() -replace '\.dll$', ''
        $name = $import.Substring($import.IndexOf('!') + 1)
        if (-not $lists.ContainsKey($dll)) {
            $file = Join-Path $CasesFolder ($Pattern.Replace('{dll}', $dll))
            $set = $null
            if (Test-Path -LiteralPath $file) {
                $set = New-Object 'System.Collections.Generic.HashSet[string]' ([StringComparer]::Ordinal)
                foreach ($line in [IO.File]::ReadAllLines($file)) { if (-not $line.StartsWith('#')) { [void]$set.Add($line.Trim()) } }
            }
            $lists[$dll] = $set
            if ($null -eq $set) { [void]$reasons.Add("the made program imports from $dll.dll, and there is no list $($Pattern.Replace('{dll}', $dll)) to check it") }
        }
        if ($null -eq $lists[$dll]) { continue }
        if (-not $lists[$dll].Contains($name)) { [void]$reasons.Add("the made program imports $import, which is not in $($Pattern.Replace('{dll}', $dll))") }
    }
    return $reasons
}

# Reads case.txt into a hashtable; 'message' collects every value.
function Read-Case([string]$Path) {
    $case = @{ 'message' = @(); 'program-file' = @() }
    foreach ($line in [IO.File]::ReadAllLines($Path, $Utf8)) {
        $text = $line.Trim()
        if ($text -eq '' -or $text.StartsWith('#')) { continue }
        $at = $text.IndexOf('=')
        if ($at -lt 1) { throw "case.txt: no '=' in line: $text" }
        $key = $text.Substring(0, $at).Trim().ToLowerInvariant()
        $value = $text.Substring($at + 1).Trim()
        if ($key -eq 'message' -or $key -eq 'program-file') { $case[$key] += $value } else { $case[$key] = $value }
    }
    return $case
}

function Get-Value($Case, [string]$Key, [string]$Default) {
    if ($Case.ContainsKey($Key)) { return $Case[$Key] } else { return $Default }
}

# Returns Text with each {char <n>} made the character with the code n (arguments, command-line).
function Expand-CharCodes([string]$Text) {
    return [regex]::Replace($Text, '\{char (\d+)\}', { param($m) [string][char][int]$m.Groups[1].Value })
}

# Puts a copy of the compiler in Folder\bin and a library where it looks for one: Kind 'repository' (the
# repository's std-lib folder), 'none', or a folder of the case (CaseFolder); Place 'up' (Folder\std-lib) or
# 'next' (Folder\bin\std-lib). Returns the copy's path.
function New-CompilerCopy([string]$Folder, [string]$Kind, [string]$Place, [string]$CaseFolder) {
    $bin = Join-Path $Folder 'bin'
    New-Item -ItemType Directory $bin -Force | Out-Null
    # Named as the given compiler (ube.com or ube.exe), so a copy of ube.com is ube.com.
    $copy = Join-Path $bin ('ube' + [IO.Path]::GetExtension($Compiler))
    Copy-Item -LiteralPath $Compiler -Destination $copy
    if ($Kind -ne 'none') {
        if ($Kind -eq 'repository') { $from = $RepositoryLibrary } else { $from = Join-Path $CaseFolder $Kind }
        if (-not (Test-Path -LiteralPath $from -PathType Container)) { throw "case.txt: no library folder '$from'" }
        if ($Place -eq 'next') { $to = Join-Path $bin 'std-lib' } else { $to = Join-Path $Folder 'std-lib' }
        Copy-Item -LiteralPath $from -Destination $to -Recurse
    }
    return $copy
}

# Runs one case; returns a list of failure reasons (empty when it passed) and the compiler's time.
function Invoke-Case([string]$Folder) {
    $case = Read-Case (Join-Path $Folder 'case.txt')
    $reasons = New-Object System.Collections.ArrayList
    $dir = Join-Path $Work ([IO.Path]::GetFileName($Folder))
    New-Item -ItemType Directory $dir | Out-Null

    # The source.
    $sourceKind = Get-Value $case 'source' 'Program.bas'
    $sourceName = Get-Value $case 'source-name' ''
    switch ($sourceKind) {
        'empty'     { if ($sourceName -eq '') { $sourceName = 'empty.bas' }; $source = Join-Path $dir $sourceName; [IO.File]::WriteAllBytes($source, [byte[]]@()) }
        'missing'   { $source = Join-Path $dir 'missing.bas' }
        'none'      { $source = '' }
        'folder'    { $source = Join-Path $dir 'folder'; New-Item -ItemType Directory $source | Out-Null }
        'long-name' { $source = Join-Path $dir (('a' * 300) + '.bas') }
        default {
            if ($sourceName -eq '') { $sourceName = $sourceKind }
            $source = Join-Path $dir $sourceName
            $sourceFolder = Split-Path -Parent $source
            if (-not (Test-Path -LiteralPath $sourceFolder)) { New-Item -ItemType Directory $sourceFolder | Out-Null }
            [IO.File]::WriteAllBytes($source, [IO.File]::ReadAllBytes((Join-Path $Folder $sourceKind)))
            if ($sourceKind -match '\.(ube|vbp)$') {
                # A project: its modules come along, with their folders.
                foreach ($file in (Get-ChildItem -LiteralPath $Folder -Recurse -File)) {
                    $relative = $file.FullName.Substring($Folder.Length + 1)
                    if ($relative -eq 'case.txt' -or $relative -eq $sourceKind) { continue }
                    $target = Join-Path $dir $relative
                    $parent = Split-Path -Parent $target
                    if (-not (Test-Path -LiteralPath $parent)) { New-Item -ItemType Directory $parent | Out-Null }
                    [IO.File]::WriteAllBytes($target, [IO.File]::ReadAllBytes($file.FullName))
                }
            }
        }
    }
    if ($case.ContainsKey('source-prefix')) {
        # A big source made on the fly: the head file (if any), the prefix file repeated, then the source file.
        $prefix = [IO.File]::ReadAllBytes((Join-Path $Folder $case['source-prefix']))
        $repeat = [int](Get-Value $case 'source-prefix-repeat' '1')
        $stream = [IO.File]::Create($source + '.tmp')
        if ($case.ContainsKey('source-head')) {
            $head = [IO.File]::ReadAllBytes((Join-Path $Folder $case['source-head']))
            $stream.Write($head, 0, $head.Length)
        }
        if ((Get-Value $case 'source-prefix-numbered' 'no') -eq 'yes') {
            # Each copy with {n} replaced by its number (1, 2, ...), so the copies can declare names of their own.
            $prefixText = [Text.Encoding]::UTF8.GetString($prefix)
            for ($i = 0; $i -lt $repeat; $i++) {
                $copy = [Text.Encoding]::UTF8.GetBytes($prefixText.Replace('{n}', [string]($i + 1)))
                $stream.Write($copy, 0, $copy.Length)
            }
        } else {
            for ($i = 0; $i -lt $repeat; $i++) { $stream.Write($prefix, 0, $prefix.Length) }
        }
        $body = [IO.File]::ReadAllBytes($source)
        $stream.Write($body, 0, $body.Length)
        $stream.Close()
        Move-Item -LiteralPath ($source + '.tmp') -Destination $source -Force
        # Read once before the compiler runs: the virus scanner checks a new file when it is first opened,
        # which took seconds for a big source that looks like a script (measured 2026-12-10), and that is
        # not the compiler's time.
        [void][IO.File]::ReadAllBytes($source)
    }
    if ($case.ContainsKey('source-size')) {
        $stream = [IO.File]::Open($source, 'Open', 'ReadWrite')
        $stream.SetLength([long]$case['source-size'])
        $stream.Close()
    }

    # The output.
    $outputKind = Get-Value $case 'output' 'new'
    $output = Join-Path $dir 'program.exe'
    $keep = [byte[]](1, 2, 3, 4)
    switch ($outputKind) {
        'new'            { }
        'existing'       { [IO.File]::WriteAllBytes($output, $keep) }
        'readonly'       { [IO.File]::WriteAllBytes($output, $keep); Set-ItemProperty $output IsReadOnly $true }
        'folder'         { $output = Join-Path $dir 'outfolder'; New-Item -ItemType Directory $output | Out-Null }
        'missing-folder' { $output = Join-Path $dir 'no\such\folder\program.exe' }
        default          { throw "case.txt: unknown output '$outputKind'" }
    }

    $arguments = (Get-Value $case 'arguments' '{source} {output}').Replace('{source}', '"' + $source + '"').Replace('{output}', '"' + $output + '"')
    $arguments = Expand-CharCodes $arguments
    # Without a time-limit of its own the limit only catches a compiler that hangs; with copies running at once
    # (-Jobs) every compile is slower, so it is 60 s there. Cases with one of their own run alone (-TimedOnly).
    $defaultLimit = '20000'
    if ($Shard -ge 0 -and -not $TimedOnly) { $defaultLimit = '60000' }
    $limit = [int](Get-Value $case 'time-limit' $defaultLimit)

    # The compiler and its library: the shared copy, or one of the case's own.
    $libraryKind = Get-Value $case 'library' 'repository'
    $libraryPlace = Get-Value $case 'library-place' 'up'
    if ($libraryPlace -ne 'up' -and $libraryPlace -ne 'next') { throw "case.txt: unknown library-place '$libraryPlace'" }
    $compilerCopy = $SharedCompiler
    if ($libraryKind -ne 'repository' -or $libraryPlace -ne 'up' -or $case.ContainsKey('lock-library')) {
        $compilerCopy = New-CompilerCopy (Join-Path $dir 'ube') $libraryKind $libraryPlace $Folder
    }
    $lockedLibrary = $null
    if ($case.ContainsKey('lock-library')) {
        $libraryRoot = Join-Path $dir 'ube'
        if ($libraryPlace -eq 'next') { $libraryRoot = Join-Path $libraryRoot 'bin' }
        $lockedLibrary = Join-Path (Join-Path $libraryRoot 'std-lib') $case['lock-library']
        if (-not (Test-Path -LiteralPath $lockedLibrary -PathType Leaf)) { throw "case.txt: no library file '$lockedLibrary'" }
    }

    # Work folders a stopped compiler left in the system's temporary folder (temp-leftovers): one of a process
    # that has ended (its handle is kept open, so Windows cannot give its number to another process meanwhile),
    # one of the same with a folder inside (not the compiler's: kept), one of this script's own running process,
    # and one whose name is not the compiler's form (both kept).
    $leftovers = $null
    if ((Get-Value $case 'temp-leftovers' 'no') -eq 'yes') {
        $ended = Start-Process -FilePath 'cmd.exe' -ArgumentList '/c exit' -WindowStyle Hidden -PassThru
        $ended.WaitForExit()
        $temp = [IO.Path]::GetTempPath()
        $leftovers = [ordered]@{
            'ended'     = Join-Path $temp ('ube-' + $ended.Id + '-0-1')
            'inner'     = Join-Path $temp ('ube-' + $ended.Id + '-0-2')
            'running'   = Join-Path $temp ('ube-' + $PID + '-0-1')
            'otherform' = Join-Path $temp ('ube-' + $ended.Id + '-zz-1')
        }
        # Each is made whole under a name no compiler removes, then renamed into place in one step: the compilers
        # of the other copies of this script, running at the same time, remove a folder of an ended process the
        # moment its name appears (one did between making 'ended' and writing into it, 2026-12-15).
        foreach ($key in $leftovers.Keys) {
            $staging = Join-Path $temp ('ubestage-' + [Guid]::NewGuid().ToString('N'))
            New-Item -ItemType Directory $staging -Force | Out-Null
            [IO.File]::WriteAllText((Join-Path $staging 'program.ll'), 'left')
            if ($key -eq 'inner') { New-Item -ItemType Directory (Join-Path $staging 'folder') -Force | Out-Null }
            if (Test-Path -LiteralPath $leftovers[$key]) { Remove-Item -LiteralPath $leftovers[$key] -Recurse -Force }
            [IO.Directory]::Move($staging, $leftovers[$key])
        }
    }

    $llvmKind = Get-Value $case 'llvm' 'system'
    $keptW6432 = $null
    if ($llvmKind -eq 'no-program') {
        $keptW6432 = $env:ProgramW6432
        $standIns = Get-NoProgramLlvm
    } elseif ($llvmKind -eq 'no-memory') {
        $keptW6432 = $env:ProgramW6432
        $standIns = Get-NoMemoryLlvm
    } elseif (($llvmKind -eq 'not-a-program') -or ($llvmKind -eq 'dll-missing') -or ($llvmKind -eq 'dll-fails') -or ($llvmKind -eq 'commit-limit')) {
        $keptW6432 = $env:ProgramW6432
        $standIns = Get-UnstartableLlvm $llvmKind
    } elseif ($llvmKind -eq 'error-mode') {
        $keptW6432 = $env:ProgramW6432
        $standIns = Get-ErrorModeLlvm
    } elseif ($llvmKind -eq 'none') {
        $keptW6432 = $env:ProgramW6432
        $standIns = Join-Path $Work 'no-llvm'
        New-Item -ItemType Directory $standIns -Force | Out-Null
    } elseif ($llvmKind -ne 'system') { throw "case.txt: unknown llvm '$llvmKind'" }

    $lock = $null
    $leftRunning = 0
    if ((Get-Value $case 'lock-source' 'no') -eq 'yes') { $lock = [IO.File]::Open($source, 'Open', 'ReadWrite', 'None') }
    if ($lockedLibrary) { $lock = [IO.File]::Open($lockedLibrary, 'Open', 'ReadWrite', 'None') }
    try {
        if ($null -ne $keptW6432) { $env:ProgramW6432 = $standIns }
        # Every compile runs in a job of its own (UbeTests.Limited), its messages in files, so a process it started and
        # left running is found and ended (0.0.298: only the cases below were). With compiler-memory-limit or
        # compiler-process-limit the job lets it commit at most that much memory, or have at most that many processes,
        # and it runs in its own folder; else in this script's current folder, as before.
        $memoryBytes = [long](Get-Value $case 'compiler-memory-limit' '0') * 1MB
        $processes = [uint32](Get-Value $case 'compiler-process-limit' '0')
        $compileFolder = $null
        if (-not ($case.ContainsKey('compiler-memory-limit') -or $case.ContainsKey('compiler-process-limit'))) { $compileFolder = [Environment]::CurrentDirectory }
        $outFile = Join-Path $dir 'ube-compiler-out.txt'
        $errFile = Join-Path $dir 'ube-compiler-err.txt'
        $watch = [Diagnostics.Stopwatch]::StartNew()
        [UbeTests.Limited]::DefaultErrorMode = ((Get-Value $case 'compiler-error-mode' 'script') -eq 'default')
        if ($case.ContainsKey('command-line')) {
            if ([string]::IsNullOrWhiteSpace($case['command-line'])) { throw "case.txt: command-line is empty" }
            if ($compilerCopy -match "[ `t]") { throw "case.txt: command-line needs a compiler path without spaces: '$compilerCopy'" }
            [UbeTests.Limited]::CommandLine = Expand-CharCodes $case['command-line'].Replace('{compiler}', $compilerCopy).Replace('{source}', '"' + $source + '"').Replace('{output}', '"' + $output + '"')
        }
        try {
            $code = [UbeTests.Limited]::RunCaptured($compilerCopy, $arguments, $memoryBytes, $processes, $limit, $outFile, $errFile, $compileFolder)
        } finally { [UbeTests.Limited]::DefaultErrorMode = $false; [UbeTests.Limited]::CommandLine = $null }
        $watch.Stop()
        $leftRunning = [UbeTests.Limited]::LeftRunning
        $run = @{ Exit = $code; Out = $Utf8.GetString([IO.File]::ReadAllBytes($outFile)); Err = $Utf8.GetString([IO.File]::ReadAllBytes($errFile)); Ms = $watch.ElapsedMilliseconds; Stopped = ($null -eq $code) }
        Remove-Item -LiteralPath $outFile, $errFile -Force -ErrorAction SilentlyContinue
    } finally {
        if ($lock) { $lock.Close() }
        if ($null -ne $keptW6432) { $env:ProgramW6432 = $keptW6432 }
    }

    if ($leftovers) {
        if (Test-Path -LiteralPath $leftovers['ended']) { [void]$reasons.Add('the work folder of a compiler that ended was left in the temporary folder') }
        foreach ($kept in @('inner', 'running', 'otherform')) {
            if (-not (Test-Path -LiteralPath (Join-Path $leftovers[$kept] 'program.ll'))) { [void]$reasons.Add("the temporary folder's $kept folder was removed; it must be kept") }
        }
        foreach ($path in $leftovers.Values) { Remove-Item -LiteralPath $path -Recurse -Force -ErrorAction SilentlyContinue }
        $ended.Dispose()
    }

    # The compiler's result. A program it started and left running was ended by RunCaptured (its job) before the
    # messages were read: a fault of its own.
    if ($leftRunning -gt 0) { [void]$reasons.Add("the compiler ended and left $leftRunning process(es) it started running: $([UbeTests.Limited]::LeftNames) (the test ended them)") }
    if ($run.Stopped) {
        [void]$reasons.Add("compiler stopped after the time limit of $limit ms")
    } else {
        $want = Get-Value $case 'compiler-exit' ''
        if ($want -ne '' -and $run.Exit -ne [int]$want) { [void]$reasons.Add("compiler exit code $($run.Exit), expected $want") }
        if ($run.Exit -ge 3 -or $run.Exit -lt 0) { [void]$reasons.Add("compiler exit code $($run.Exit) means a fault in UBE or a crash") }
    }
    if ($run.Out.Length -gt 0) { [void]$reasons.Add("compiler wrote to standard output: $($run.Out.Trim())") }
    foreach ($text in $case['message']) {
        $text = $text.Replace('{source}', $source).Replace('{output}', $output)
        # {system-text <code> <insert>}: Windows' text for an error code, in the PC's language, with <insert> for its "%1".
        $text = [regex]::Replace($text, '\{system-text (\d+) ([^}]*)\}', { param($m) (New-Object ComponentModel.Win32Exception ([int]$m.Groups[1].Value)).Message.Replace('%1', $m.Groups[2].Value) })
        if (-not $run.Err.Contains($text)) { [void]$reasons.Add("message missing: '$text'") }
    }
    if ((Get-Value $case 'no-message' 'no') -eq 'yes' -and $run.Err.Length -gt 0) { [void]$reasons.Add("unexpected message: $($run.Err.Trim())") }
    if ($case['message'].Count -gt 0 -and $reasons.Count -gt 0) { [void]$reasons.Add("the compiler said: $($run.Err.Trim())") }

    # The output file afterwards.
    if (-not $run.Stopped -and $run.Exit -ne 0) {
        if ($outputKind -eq 'new' -and (Test-Path -LiteralPath $output)) { [void]$reasons.Add('a failed compile left an output file behind') }
        if ($outputKind -eq 'existing' -or $outputKind -eq 'readonly') {
            $now = [IO.File]::ReadAllBytes($output)
            if ([Convert]::ToBase64String($now) -ne [Convert]::ToBase64String($keep)) { [void]$reasons.Add('a failed compile changed the existing output file') }
        }
    }
    if ($outputKind -eq 'readonly') { Set-ItemProperty $output IsReadOnly $false }

    # The made program.
    if ($case.ContainsKey('program-exit') -and -not $run.Stopped -and $run.Exit -eq 0) {
        if (-not (Test-Path -LiteralPath $output)) {
            [void]$reasons.Add('the compiler reported success but made no program')
        } else {
            # program-arguments, with {repository} and {case}, in every way the program runs (as run-tests.sh passes them).
            $programArguments = ([string]$case['program-arguments']).Replace('{repository}', '"' + $RepositoryRoot + '"').Replace('{case}', '"' + $Folder + '"')
            if (($case['program-error-closed'] -eq 'yes') -or ($case['program-output-missing'] -eq 'yes')) {
                $outPath = Join-Path $dir 'ube-program-out.txt'
                $errPath = Join-Path $dir 'ube-program-err.txt'
                Remove-Item -LiteralPath $outPath, $errPath -ErrorAction SilentlyContinue
                $code = [UbeTests.Limited]::RunMissing($output, $programArguments, 10000, ($case['program-error-closed'] -eq 'yes'), $outPath, $errPath)
                $outText = ''
                if (Test-Path -LiteralPath $outPath) { $outText = $Utf8.GetString([IO.File]::ReadAllBytes($outPath)) }
                $errText = ''
                if (Test-Path -LiteralPath $errPath) { $errText = $Utf8.GetString([IO.File]::ReadAllBytes($errPath)) }
                $program = @{ Exit = $code; Out = $outText; Err = $errText; Stopped = ($null -eq $code) }
            } elseif ($case.ContainsKey('program-memory-limit')) {
                $inputPath = $null
                if ($case.ContainsKey('program-input')) { $inputPath = Join-Path $Folder $case['program-input'] }
                $errPath = Join-Path $dir 'ube-program-err.txt'
                $code = [UbeTests.Limited]::Run($output, $programArguments, [long]$case['program-memory-limit'] * 1MB, 10000, $inputPath, $errPath)
                $program = @{ Exit = $code; Out = ''; Err = $Utf8.GetString([IO.File]::ReadAllBytes($errPath)); Stopped = ($null -eq $code) }
            } else {
                $inputBytes = $null
                if ($case.ContainsKey('program-input')) { $inputBytes = [IO.File]::ReadAllBytes((Join-Path $Folder $case['program-input'])) }
                if ($case['program-console'] -eq 'yes') {
                    $arguments = '"' + $output + '"'
                    if ($case.ContainsKey('program-input')) { $arguments += ' "' + (Join-Path $Folder $case['program-input']) + '"' } else { $arguments += ' -' }
                    if ($case['program-console-colors'] -eq 'yes') { $arguments += ' colors' } else { $arguments += ' plain' }
                    # The program's arguments go to console-host.exe in a file of their own, so their quotes stay as they are.
                    if ($programArguments.Length -gt 0) {
                        $argumentsPath = Join-Path $dir 'ube-program-arguments.txt'
                        [IO.File]::WriteAllText($argumentsPath, $programArguments, $Utf8)
                        $arguments += ' "' + $argumentsPath + '"'
                    }
                    $program = Invoke-Hidden (Get-ConsoleHost) $arguments 15000 $null $false $false $dir
                } else {
                    $program = Invoke-Hidden $output $programArguments 10000 $inputBytes ($case['program-output-closed'] -eq 'yes') ($case['program-input-open'] -eq 'yes') $dir
                }
            }
            if ($program.Stopped) {
                [void]$reasons.Add('the made program was stopped after 10000 ms')
            } elseif ($program.Exit -ne [int]$case['program-exit']) {
                [void]$reasons.Add("the made program's exit code is $($program.Exit), expected $($case['program-exit'])")
            }
            if ($case.ContainsKey('program-imports')) {
                $imports = Get-Imports $output
                if ($imports -ne $case['program-imports']) { [void]$reasons.Add("the made program imports '$imports', expected '$($case['program-imports'])'") }
            }
            if ($case.ContainsKey('program-imports-known')) {
                foreach ($reason in (Get-UnknownImports $output (Split-Path -Parent $Folder) $case['program-imports-known'])) { [void]$reasons.Add($reason) }
            }
            if ($case.ContainsKey('program-subsystem')) {
                $bytes = [IO.File]::ReadAllBytes($output)
                $subsystem = [BitConverter]::ToUInt16($bytes, [BitConverter]::ToInt32($bytes, 0x3c) + 0x5c)
                $kind = switch ($subsystem) { 2 { 'windows' } 3 { 'console' } default { "$subsystem" } }
                if ($kind -ne $case['program-subsystem']) { [void]$reasons.Add("the made program is a $kind program, expected $($case['program-subsystem'])") }
            }
            if ($case.ContainsKey('program-size-max')) {
                $size = (Get-Item -LiteralPath $output).Length
                if ($size -gt [long]$case['program-size-max']) { [void]$reasons.Add("the made program has $size bytes, at most $($case['program-size-max']) expected") }
            }
            if ($case.ContainsKey('program-output')) {
                $expected = $Utf8.GetString([IO.File]::ReadAllBytes((Join-Path $Folder $case['program-output'])))
                if ($program.Out -cne $expected) { [void]$reasons.Add("the made program's output differs: '$($program.Out)'") }
            } elseif ($case.ContainsKey('program-output-length')) {
                if ($program.OutLength -ne [long]$case['program-output-length']) { [void]$reasons.Add("the made program wrote $($program.OutLength) bytes, expected $($case['program-output-length'])") }
            } elseif ($program.Out.Length -gt 0) {
                [void]$reasons.Add("the made program wrote output: '$($program.Out.Trim())'")
            }
            if ($case.ContainsKey('program-error')) {
                $expected = $Utf8.GetString([IO.File]::ReadAllBytes((Join-Path $Folder $case['program-error'])))
                if ($program.Err -cne $expected) { [void]$reasons.Add("the made program's standard error differs: '$($program.Err)'") }
            } elseif ($program.Err -match '(^|\n)Run-time error -?[0-9]+') {
                # Without program-error, a made program that ends with an error no handler took fails the case (0.0.300): its
                # exit code 1 must not pass a case that expects 1 for its own reasons.
                [void]$reasons.Add("the made program ended with a run-time error no handler took: '$($program.Err.Trim())'")
            }
            foreach ($spec in $case['program-file']) {
                # "<file the program writes> <file in the case folder>": the two must hold the same bytes.
                $parts = $spec.Split(' ', 2)
                if ($parts.Count -ne 2) { throw "case.txt: program-file needs two file names: $spec" }
                $written = Join-Path $dir $parts[0]
                if (-not (Test-Path -LiteralPath $written)) {
                    [void]$reasons.Add("the made program wrote no file $($parts[0])")
                } else {
                    $got = [IO.File]::ReadAllBytes($written)
                    $want = [IO.File]::ReadAllBytes((Join-Path $Folder $parts[1].Trim()))
                    if ([Convert]::ToBase64String($got) -ne [Convert]::ToBase64String($want)) {
                        [void]$reasons.Add("the file $($parts[0]) the made program wrote differs from $($parts[1].Trim()) ($($got.Length) bytes, expected $($want.Length))")
                    }
                }
            }
        }
    }
    return @{ Reasons = $reasons; Ms = $run.Ms }
}

# Returns paths in ordinal order of the text they have with / for \ (not the PC's language: Danish puts "aa" after
# "z", and its order passes over "-"), so run-tests.sh orders the same files the same on Linux (0.0.293).
function Get-OrdinalOrder([string[]]$Paths) {
    if ($Paths.Count -eq 0) { return @() }
    $keys = [string[]]@($Paths | ForEach-Object { $_.Replace('\', '/') })
    $items = [string[]]@($Paths)
    [Array]::Sort($keys, $items, [StringComparer]::Ordinal)
    return $items
}

# Returns the compiler-memory-limit (MB) of the case CaseName in the folder CasesRoot, 0 when it has none. A damaged
# copy of the case gets it in the never-crash test, so a copy that still needs much memory (constants that double)
# does not depend on the PC's memory (0.0.297). run-tests.sh's make_damaged_inputs reads the same key.
function Get-CaseMemoryLimit([string]$CasesRoot, [string]$CaseName) {
    $path = Join-Path (Join-Path $CasesRoot $CaseName) 'case.txt'
    if (-not (Test-Path -LiteralPath $path -PathType Leaf)) { return 0 }
    return [long](Get-Value (Read-Case $path) 'compiler-memory-limit' '0')
}

# Makes the damaged inputs for the never-crash test from a fixed seed, so a failure can be repeated: random
# bytes, every case's source cut off and changed at random places, very long lines and deep nesting.
# run-tests.sh makes the same inputs from the same seed (its perl copy of System.Random and of this function):
# change both together.
function New-DamagedInputs([int]$Seed) {
    $random = New-Object System.Random($Seed)
    $inputs = New-Object System.Collections.ArrayList
    $ascii = [Text.Encoding]::ASCII
    for ($i = 1; $i -le 40; $i++) {
        $bytes = New-Object byte[] ($random.Next(1, 3000))
        $random.NextBytes($bytes)
        [void]$inputs.Add(@{ Name = "random-bytes-$i"; Bytes = $bytes })
    }
    $casesRoot = (Resolve-Path -LiteralPath $Cases).Path.TrimEnd('\')
    $sources = @(Get-OrdinalOrder @(Get-ChildItem -LiteralPath $Cases -Recurse -File -Filter '*.bas' | ForEach-Object { $_.FullName.Substring($casesRoot.Length + 1) }) | ForEach-Object { Get-Item -LiteralPath (Join-Path $casesRoot $_) })
    foreach ($file in $sources) {
        $original = [IO.File]::ReadAllBytes($file.FullName)
        if ($original.Length -lt 2) { continue }
        $memoryLimit = Get-CaseMemoryLimit $casesRoot $file.FullName.Substring($casesRoot.Length + 1).Split('\')[0]
        for ($j = 1; $j -le 2; $j++) {
            $cut = $random.Next(1, $original.Length)
            [void]$inputs.Add(@{ Name = "cut-$($file.Directory.Name)-$cut"; Bytes = $original[0..($cut - 1)]; MemoryLimit = $memoryLimit })
        }
        $changed = [byte[]]$original.Clone()
        for ($k = 0; $k -lt 3; $k++) { $changed[$random.Next(0, $changed.Length)] = [byte]$random.Next(0, 256) }
        [void]$inputs.Add(@{ Name = "changed-$($file.Directory.Name)"; Bytes = $changed; MemoryLimit = $memoryLimit })
    }
    # Projects: every file of the case comes along; once the project file and once a module is damaged.
    $projects = @(Get-OrdinalOrder @(Get-ChildItem -LiteralPath $Cases -Recurse -File -Filter '*.ube' | ForEach-Object { $_.FullName.Substring($casesRoot.Length + 1) }) | ForEach-Object { Get-Item -LiteralPath (Join-Path $casesRoot $_) })
    foreach ($project in $projects) {
        # The case's folder: the project file may be in a folder of the case.
        $caseName = $project.FullName.Substring((Resolve-Path -LiteralPath $Cases).Path.TrimEnd('\').Length + 1).Split('\')[0]
        $folder = Join-Path (Resolve-Path -LiteralPath $Cases).Path $caseName
        $files = @{}
        foreach ($file in (Get-ChildItem -LiteralPath $folder -Recurse -File)) {
            $relative = $file.FullName.Substring($folder.Length + 1)
            if ($relative -ne 'case.txt') { $files[$relative] = [IO.File]::ReadAllBytes($file.FullName) }
        }
        $modules = @(Get-OrdinalOrder @($files.Keys | Where-Object { $_ -match '\.bas$' }))
        $projectName = $project.FullName.Substring($folder.Length + 1)
        $memoryLimit = Get-CaseMemoryLimit $casesRoot $caseName
        foreach ($target in @($projectName) + @($modules | Select-Object -First 1)) {
            if (-not $target) { continue }
            $original = $files[$target]
            if ($original.Length -lt 2) { continue }
            $cut = $random.Next(1, $original.Length)
            $changed = [byte[]]$original.Clone()
            for ($k = 0; $k -lt 3; $k++) { $changed[$random.Next(0, $changed.Length)] = [byte]$random.Next(0, 256) }
            foreach ($variant in @(@{ Kind = "cut-$cut"; Bytes = $original[0..($cut - 1)] }, @{ Kind = 'changed'; Bytes = $changed })) {
                $copy = @{}
                foreach ($key in $files.Keys) { $copy[$key] = $files[$key] }
                $copy[$target] = [byte[]]$variant.Bytes
                [void]$inputs.Add(@{ Name = "project-$caseName-$($variant.Kind)-$([IO.Path]::GetFileName($target))"; Files = $copy; Source = $projectName; MemoryLimit = $memoryLimit })
            }
        }
    }
    $main = "Function Main() As Long`r`n  Main = {0}`r`nEnd Function`r`n"
    [void]$inputs.Add(@{ Name = 'signs-100000'; Bytes = $ascii.GetBytes(($main -f (('- ' * 100000) + '1'))) })
    [void]$inputs.Add(@{ Name = 'digits-100000'; Bytes = $ascii.GetBytes(($main -f ('7' * 100000))) })
    [void]$inputs.Add(@{ Name = 'line-of-2MB'; Bytes = $ascii.GetBytes(('x' * 2097152)) })
    [void]$inputs.Add(@{ Name = 'line-ends-1000000'; Bytes = $ascii.GetBytes(("`r`n" * 1000000)) })
    [void]$inputs.Add(@{ Name = 'sub-main-100000'; Bytes = $ascii.GetBytes(("Sub Main()`r`n" * 100000)) })
    [void]$inputs.Add(@{ Name = 'assignments-10000'; Bytes = $ascii.GetBytes(("Function Main() As Long`r`n" + ("  Main = 1`r`n" * 10000) + "End Function`r`n")) })
    [void]$inputs.Add(@{ Name = 'string-of-1MB'; Bytes = $ascii.GetBytes(('Attribute VB_Name = "' + ('s' * 1048576) + '"')) })
    return $inputs
}

# Feeds every damaged input to the compiler. It must never crash or hang: exit code 0, 1 or 2, nothing on
# standard output, and a message whenever it refuses. Returns the number of failures; failing inputs are kept.
function Invoke-NeverCrash([int]$Seed) {
    $failures = 0
    $count = 0
    $messages = New-Object System.Collections.ArrayList
    $keep = Join-Path ([IO.Path]::GetTempPath()) 'ube-never-crash-failures'
    $dir = Join-Path $Work 'never-crash'
    New-Item -ItemType Directory $dir | Out-Null
    $index = -1
    foreach ($item in (New-DamagedInputs $Seed)) {
        # A copy started by -Jobs takes every Shards-th input (they are made the same in every copy).
        $index++
        if ($Shard -ge 0 -and ($index % $Shards) -ne $Shard) { continue }
        $count++
        $output = Join-Path $dir 'program.exe'
        if ($item.ContainsKey('Files')) {
            # A project: written into a folder of its own.
            $projectDir = Join-Path $dir ('project-' + $count)
            foreach ($relative in $item.Files.Keys) {
                $target = Join-Path $projectDir $relative
                $parent = Split-Path -Parent $target
                if (-not (Test-Path -LiteralPath $parent)) { New-Item -ItemType Directory $parent | Out-Null }
                [IO.File]::WriteAllBytes($target, [byte[]]$item.Files[$relative])
            }
            $source = Join-Path $projectDir $item.Source
            $item.Bytes = [IO.File]::ReadAllBytes($source)
        } else {
            $source = Join-Path $dir 'Program.bas'
            [IO.File]::WriteAllBytes($source, [byte[]]$item.Bytes)
        }
        # In a job of its own, as every compile of a case (a process it left running is found and ended); a damaged copy
        # of a case with a compiler-memory-limit in a job that lets it commit that much (as the case), in the compiler's
        # folder; the others in this script's current folder, as before.
        $compileFolder = $null
        $memoryBytes = [long]0
        if ($item.MemoryLimit -gt 0) { $memoryBytes = [long]$item.MemoryLimit * 1MB } else { $compileFolder = [Environment]::CurrentDirectory }
        $outFile = Join-Path $dir 'ube-compiler-out.txt'
        $errFile = Join-Path $dir 'ube-compiler-err.txt'
        $code = [UbeTests.Limited]::RunCaptured($SharedCompiler, ('"' + $source + '" "' + $output + '"'), $memoryBytes, 0, 20000, $outFile, $errFile, $compileFolder)
        $leftRunning = [UbeTests.Limited]::LeftRunning
        $run = @{ Exit = $code; Out = $Utf8.GetString([IO.File]::ReadAllBytes($outFile)); Err = $Utf8.GetString([IO.File]::ReadAllBytes($errFile)); Stopped = ($null -eq $code) }
        Remove-Item -LiteralPath $outFile, $errFile -Force -ErrorAction SilentlyContinue
        $problem = ''
        if ($leftRunning -gt 0) { $problem = "the compiler left $leftRunning process(es) it started running: $([UbeTests.Limited]::LeftNames) (the test ended them)" }
        elseif ($run.Stopped) { $problem = 'stopped after 20000 ms' }
        elseif ($run.Exit -lt 0 -or $run.Exit -gt 2) { $problem = "exit code $($run.Exit): $($run.Err.Trim())" }
        elseif ($run.Out.Length -gt 0) { $problem = 'wrote to standard output' }
        elseif ($run.Exit -ne 0 -and $run.Err.Length -eq 0) { $problem = "exit code $($run.Exit) without a message" }
        elseif ($run.Exit -eq 0 -and -not (Test-Path -LiteralPath $output)) { $problem = 'reported success but made no program' }
        if ($problem -ne '') {
            $failures++
            if (-not (Test-Path $keep)) { New-Item -ItemType Directory $keep | Out-Null }
            $saved = Join-Path $keep ($item.Name + '.bas')
            [IO.File]::WriteAllBytes($saved, [byte[]]$item.Bytes)
            [void]$messages.Add(("FAIL never-crash {0} (seed {1}): {2}. Input kept in {3}" -f $item.Name, $Seed, ($problem -replace "`r?`n", ' | '), $saved))
        }
        Remove-Item -LiteralPath $output -Force -ErrorAction SilentlyContinue
    }
    return @{ Failures = $failures; Count = $count; Messages = $messages }
}

# The memory-limit sweep (0.0.298; tests/memory-limits.sh is its Linux half): Hello world is compiled under each job
# commit limit (MB) in MemoryLimits, each a case of its own named memory-limits-<MB> (spread over the copies as the
# cases; -Only selects them by that name; not with -TimedOnly). Each must end within MemoryLimitMs with success (exit
# code 0, the program made, no message) or with the memory message alone (exit code 2, one line "Error: There is not
# memory enough ..."): anything else fails, such as a hang, a crash, an internal error, "File too large" or a false
# error in the source (0.0.297 failed in lld-link from 41 to 140 MB). Where Windows cannot start the compiler at all
# (MemoryLimitsNoStart MB and less: its first commit fails, 0xC000012D, or the VB6 seed's runtime cannot start,
# 0xC0000142) that status is accepted, plainly, with no message (measured at 1 MB, both compilers). Each compile gets a
# TEMP of its own, which must be empty afterwards: the compile's temporary folder is removed however it ends
# (0.0.300). Every MB from 1 to 60 (0.0.300: the self-built compiler of 0.0.299, under the silent error rule, hung at
# 22 limits between 6 and 34 MB and gave false errors in the source at six others; with VB6's propagation every one of
# them gives the memory message), then every 10 MB to 160 (lld-link's threads, 0.0.297). The self-built compiler needs
# 43 MB for Hello world, the seed 36 MB. About 70 compiles of 0.1 to 1.2 s each, spread over the copies.
$MemoryLimits = @(1..60) + @(70, 80, 90, 100, 110, 120, 130, 140, 150, 160)
$MemoryLimitsNoStart = 1
$MemoryLimitMs = 30000

# Compiles Hello world with the shared compiler in a job that lets it commit Mb MB (the memory-limit sweep). Returns
# the reasons it failed (none: passed) and the compiler's time.
function Invoke-MemoryLimit([int]$Mb) {
    $reasons = New-Object Collections.ArrayList
    $dir = Join-Path $Work ('memory-limits-' + $Mb)
    New-Item -ItemType Directory $dir | Out-Null
    $source = Join-Path $dir 'Program.bas'
    [IO.File]::WriteAllText($source, ("Sub Main()`r`n  Console.WriteLine ""Hello"" & CStr(42)`r`nEnd Sub`r`n"), $Utf8)
    $output = Join-Path $dir 'program.exe'
    $outFile = Join-Path $dir 'ube-compiler-out.txt'
    $errFile = Join-Path $dir 'ube-compiler-err.txt'
    # A TEMP of its own (this copy of the script is a process of its own, and the compiler takes its environment).
    $temp = Join-Path $dir 'temp'
    New-Item -ItemType Directory $temp | Out-Null
    $keptTemp = $env:TEMP; $keptTmp = $env:TMP
    $env:TEMP = $temp; $env:TMP = $temp
    $watch = [Diagnostics.Stopwatch]::StartNew()
    try {
        $code = [UbeTests.Limited]::RunCaptured($SharedCompiler, ('"' + $source + '" "' + $output + '"'), ([long]$Mb * 1MB), 0, $MemoryLimitMs, $outFile, $errFile, $null)
    } finally {
        $env:TEMP = $keptTemp; $env:TMP = $keptTmp
    }
    $watch.Stop()
    $leftRunning = [UbeTests.Limited]::LeftRunning
    $out = $Utf8.GetString([IO.File]::ReadAllBytes($outFile))
    $err = $Utf8.GetString([IO.File]::ReadAllBytes($errFile)).Trim()
    $lines = @($err -split "`r?`n" | Where-Object { $_.Length -gt 0 })
    if ($leftRunning -gt 0) { [void]$reasons.Add("the compiler left $leftRunning process(es) it started running: $([UbeTests.Limited]::LeftNames) (the test ended them)") }
    $leftTemp = @(Get-ChildItem -LiteralPath $temp -Force | ForEach-Object { $_.Name })
    if ($leftTemp.Count -gt 0) { [void]$reasons.Add("the compiler left in its TEMP: $($leftTemp -join ', ')") }
    if ($null -eq $code) {
        [void]$reasons.Add("no end within $MemoryLimitMs ms (a hang)")
    } elseif ($Mb -le $MemoryLimitsNoStart -and ($code -eq -1073741523 -or $code -eq -1073741502) -and $err.Length -eq 0 -and $out.Length -eq 0) {
        # Windows could not start the compiler at all (0xC000012D: its first commit failed; 0xC0000142: the seed's VB6
        # runtime could not start): accepted as Windows says it.
    } elseif ($code -eq 0) {
        if (-not (Test-Path -LiteralPath $output)) { [void]$reasons.Add('exit code 0, but no program was made') }
        if ($err.Length -gt 0) { [void]$reasons.Add("exit code 0 with a message: $err") }
    } elseif (-not ($code -eq 2 -and $lines.Count -eq 1 -and $lines[0].StartsWith('Error: There is not memory enough ') -and -not $err.Contains('File too large'))) {
        [void]$reasons.Add("exit code $code, neither success nor the memory message alone: $err")
    }
    if ($out.Length -gt 0) { [void]$reasons.Add("the compiler wrote to standard output: $($out.Trim())") }
    return @{ Reasons = $reasons; Ms = $watch.ElapsedMilliseconds }
}

New-Item -ItemType Directory $Work | Out-Null
$total = 0; $passed = 0; $compilerMs = 0; $slowest = ''; $slowestMs = -1
# The repository's library (tests\..\std-lib); the compiler most cases use is a copy with it one folder up.
$RepositoryRoot = Split-Path -Parent (Split-Path -Parent $MyInvocation.MyCommand.Path)
$RepositoryLibrary = Join-Path $RepositoryRoot 'std-lib'
try {
    $SharedCompiler = New-CompilerCopy (Join-Path $Work 'ube') 'repository' 'up' ''
    $caseIndex = -1
    foreach ($folder in (Get-ChildItem -LiteralPath $Cases -Directory | Sort-Object Name)) {
        if ($Only -ne '' -and $folder.Name -notlike $Only) { continue }
        if (-not (Test-Path -LiteralPath (Join-Path $folder.FullName 'case.txt'))) { continue }
        # A copy started by -Jobs takes every Shards-th case; the cases with a time-limit of their own (speed
        # tests) are left to the copy that runs alone afterwards (-TimedOnly).
        if ($Shard -ge 0) {
            $timed = ([IO.File]::ReadAllText((Join-Path $folder.FullName 'case.txt')) -match '(?m)^\s*time-limit\s*=')
            if ($timed -ne [bool]$TimedOnly) { continue }
            $caseIndex++
            if (($caseIndex % $Shards) -ne $Shard) { continue }
        }
        $total++
        try {
            $result = Invoke-Case $folder.FullName
        } catch {
            $result = @{ Reasons = @("the test itself failed: $($_.Exception.Message)"); Ms = 0 }
        }
        $compilerMs += $result.Ms
        if ($result.Ms -gt $slowestMs) { $slowestMs = $result.Ms; $slowest = $folder.Name }
        if ($result.Reasons.Count -eq 0) {
            $passed++
        } else {
            Write-Output ("FAIL {0}: {1}" -f $folder.Name, (($result.Reasons -join '; ') -replace "`r?`n", ' | '))
        }
    }
    # The memory-limit sweep, each limit a case (MemoryLimits).
    if (-not $TimedOnly) {
        for ($limitIndex = 0; $limitIndex -lt $MemoryLimits.Count; $limitIndex++) {
            $name = 'memory-limits-' + $MemoryLimits[$limitIndex]
            if ($Only -ne '' -and $name -notlike $Only) { continue }
            if ($Shard -ge 0 -and ($limitIndex % $Shards) -ne $Shard) { continue }
            $total++
            try {
                $result = Invoke-MemoryLimit $MemoryLimits[$limitIndex]
            } catch {
                $result = @{ Reasons = @("the test itself failed: $($_.Exception.Message)"); Ms = 0 }
            }
            $compilerMs += $result.Ms
            if ($result.Ms -gt $slowestMs) { $slowestMs = $result.Ms; $slowest = $name }
            if ($result.Reasons.Count -eq 0) {
                $passed++
            } else {
                Write-Output ("FAIL {0}: {1}" -f $name, (($result.Reasons -join '; ') -replace "`r?`n", ' | '))
            }
        }
    }
    if ($Only -eq '' -and $NeverCrashSeed -ge 0 -and -not $TimedOnly) {
        $watch = [Diagnostics.Stopwatch]::StartNew()
        $crash = Invoke-NeverCrash $NeverCrashSeed
        foreach ($line in $crash.Messages) { Write-Output $line }
        $neverCrashLine = ("Never-crash test (seed {0}): {1} of {2} damaged inputs handled, {3} ms." -f $NeverCrashSeed, ($crash.Count - $crash.Failures), $crash.Count, $watch.ElapsedMilliseconds)
        if ($Shard -lt 0) {
            $total++
            if ($crash.Failures -eq 0) { $passed++ }
        }
    }
} finally {
    Get-ChildItem -LiteralPath $Work -Recurse -File -ErrorAction SilentlyContinue | ForEach-Object { $_.IsReadOnly = $false }
    Remove-Item -LiteralPath $Work -Recurse -Force -ErrorAction SilentlyContinue
}
if ($Shard -ge 0) {
    # A copy started by -Jobs: one line for the script that started it (cases, passed, compiler ms, slowest
    # ms, damaged inputs, their failures, whether the never-crash test ran, the slowest case's name).
    $crashRan = 0; $crashCount = 0; $crashFailures = 0
    if ($neverCrashLine) { $crashRan = 1; $crashCount = $crash.Count; $crashFailures = $crash.Failures }
    Write-Output ("SHARD {0} {1} {2} {3} {4} {5} {6} {7}" -f $total, $passed, $compilerMs, $slowestMs, $crashCount, $crashFailures, $crashRan, $slowest)
    exit 0
}
if ($neverCrashLine) { Write-Output $neverCrashLine }
Write-Output ("{0} of {1} cases passed. Compiler time: {2} ms in all, slowest {3} ({4} ms)." -f $passed, $total, $compilerMs, $slowest, $slowestMs)
if ($passed -eq $total -and $total -gt 0) { exit 0 } else { exit 1 }
