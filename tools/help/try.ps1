# try.ps1 file.bas|project.ube [arguments] [-Stdin text] [-Flags "-debug"]: builds a small program and runs it, with time limits.
# A program that is not a console program is only built, because its windows would come up on the desktop.
param([Parameter(Mandatory)][string]$Source, [string]$Arguments = '', [string]$Stdin = '', [string]$Flags = '')
$repo = (Resolve-Path (Join-Path $PSScriptRoot '..\..')).Path; $src = (Resolve-Path $Source).Path
$exe = [IO.Path]::ChangeExtension($src, '.exe'); $utf8 = New-Object Text.UTF8Encoding $false; [Console]::OutputEncoding = $utf8
function Run($file, $arg, $in, $seconds) {
  $i = New-Object Diagnostics.ProcessStartInfo $file, $arg; $i.WorkingDirectory = Split-Path $src
  $i.UseShellExecute = $false; $i.CreateNoWindow = $true; $i.RedirectStandardInput = $true; $i.RedirectStandardOutput = $true; $i.RedirectStandardError = $true
  $i.StandardOutputEncoding = $utf8; $i.StandardErrorEncoding = $utf8
  $p = [Diagnostics.Process]::Start($i); $o = $p.StandardOutput.ReadToEndAsync(); $e = $p.StandardError.ReadToEndAsync()
  if ($in) { $b = $utf8.GetBytes($in.Replace('\n', "`r`n") + "`r`n"); $p.StandardInput.BaseStream.Write($b, 0, $b.Length); $p.StandardInput.BaseStream.Flush() }
  $p.StandardInput.Close()
  if (!$p.WaitForExit($seconds * 1000)) { try { $p.Kill() } catch {}; "*** stopped after $seconds seconds ***"; $script:code = -1; return }
  $p.WaitForExit(); $script:code = $p.ExitCode; $o.Result + $e.Result
}
$gate = New-Object Threading.Semaphore 4, 4, 'ube-help-compile'; $held = $gate.WaitOne(120000)
try { $t = Run "$repo\temp\helpwork\head19\ubec.com" """$src"" ""$exe"" $Flags" '' 120 } finally { if ($held) { [void]$gate.Release() } }
if ($code -ne 0) { "NOT BUILT`n$t"; exit 1 }
if ($t -match 'warning') { $t }
if ([IO.File]::ReadAllText($src) -notmatch '(?im)^\s*Option\s+Console|^\s*Console=Yes') { "built only (no console program): $exe"; exit 0 }
Run $exe $Arguments $Stdin 20; "[exit code $code]"
