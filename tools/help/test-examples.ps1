# Builds and runs the examples shown in help/ and compares their output with the page.
#   test-examples.ps1 -Page reference/mid*     only these pages (without: all)
#   -Show    print the output of every example, also when it is right
#   -Fill    write the real output into the page where it differs. Read it afterwards!
#   -Part 2/5   only the second of five parts, to run the parts at the same time (at most five)
# The compiler is temp/helpwork/head10/ubec.com, or -Compiler. The rules are in help/AUTHORING.md.
param([string[]]$Page = @('*'), [switch]$Show, [switch]$Fill, [string]$Compiler, [string]$Part = '1/1')
$ErrorActionPreference = 'Stop'
$repo = (Resolve-Path (Join-Path $PSScriptRoot '..\..')).Path; $help = "$repo\help"
if (!$Compiler) { $Compiler = "$repo\temp\helpwork\head10\ubec.com" }
$utf8 = New-Object Text.UTF8Encoding $false
$llvm = Split-Path (Get-Command clang.exe, 'C:\Program Files\LLVM\bin\clang.exe' -ErrorAction SilentlyContinue | Select-Object -First 1).Source   # for the .rc files
$mine, $of = $Part.Split('/') | ForEach-Object { [int]$_ }; $number = 0
$gate = New-Object Threading.Semaphore 4, 4, 'ube-help-compile'   # at most four compiles at a time on this PC
$ok = 0; $bad = 0; $ran = 0
function Attr([string]$tag, [string]$name) { $m = [regex]::Match($tag, "\b$name=""([^""]*)"""); if ($m.Success) { [Net.WebUtility]::HtmlDecode($m.Groups[1].Value) } }
function Run([string]$exe, [string]$arguments, [string]$dir, [string]$stdin, [int]$seconds) {
  $i = New-Object Diagnostics.ProcessStartInfo $exe, $arguments
  $i.WorkingDirectory = $dir; $i.UseShellExecute = $false; $i.CreateNoWindow = $true
  $i.RedirectStandardOutput = $true; $i.RedirectStandardError = $true; $i.RedirectStandardInput = $true
  $i.StandardOutputEncoding = $utf8; $i.StandardErrorEncoding = $utf8
  $p = [Diagnostics.Process]::Start($i)
  $o = $p.StandardOutput.ReadToEndAsync(); $e = $p.StandardError.ReadToEndAsync()
  if ($stdin) { $b = $utf8.GetBytes($stdin + "`r`n"); $p.StandardInput.BaseStream.Write($b, 0, $b.Length); $p.StandardInput.BaseStream.Flush() }
  $p.StandardInput.Close()
  if (!$p.WaitForExit($seconds * 1000)) { try { $p.Kill() } catch {}; return @{ Text="*** stopped after $seconds seconds ***"; Code=-1 } }
  $p.WaitForExit()
  @{ Text = $o.Result + $e.Result; Code = $p.ExitCode }
}
function Norm([string]$s) { (($s.Replace("`r`n","`n").Split("`n") | ForEach-Object { $_.TrimEnd() }) -join "`n").Trim("`n") }
foreach ($file in Get-ChildItem $help -Recurse -Filter *.html) {
  $path = $file.FullName.Substring($help.Length + 1).Replace('\','/')
  if (!@($Page | Where-Object { $path -like $_ }).Count) { continue }
  if (![IO.File]::ReadAllText($file.FullName).Contains('data-example=')) { continue }
  if (($number++ % $of) + 1 -ne $mine) { continue }   # whole pages, so that -Fill is safe too
  $text = [IO.File]::ReadAllText($file.FullName, $utf8).Replace("`r`n","`n"); $changed = $false
  $names = @(); $parts = @{}
  foreach ($m in [regex]::Matches($text, '(?s)<pre([^>]*\bdata-example="([^"]+)"[^>]*)><code>(.*?)</code></pre>')) {
    $x = $m.Groups[2].Value; if (!$parts[$x]) { $parts[$x] = New-Object Collections.ArrayList; $names += $x }
    [void]$parts[$x].Add(@{ Tag=$m.Groups[1].Value; Code=[Net.WebUtility]::HtmlDecode($m.Groups[3].Value) })
  }
  foreach ($x in $names) {
    $id = "$path [$x]"; $ran++
    $dir = "$repo\temp\helpwork\ex\" + $path.Replace('/','_').Replace('.html','') + "_$x"
    if (Test-Path $dir) { Remove-Item -Recurse -Force $dir }; [void](New-Item -ItemType Directory $dir)
    $first = $parts[$x][0]; $shown = @()
    if (Attr $first.Tag 'data-file') {
      # one file for each piece; a project file is written for them unless the example shows one (the last one shown is the program)
      $project = "Type=Exe`r`n"; $shown = @()
      foreach ($piece in $parts[$x]) {
        $name = Attr $piece.Tag 'data-file'; $base = [IO.Path]::GetFileNameWithoutExtension($name); $code = $piece.Code.Replace("`n","`r`n") + "`r`n"
        switch ([IO.Path]::GetExtension($name)) {
          '.ube' { $shown += $name }
          '.cls' {
            $project += "Class=$base; $name`r`n"
            if ($code -notlike 'VERSION*') { $code = "VERSION 1.0 CLASS`r`nBEGIN`r`n  MultiUse = -1  'True`r`nEND`r`nAttribute VB_Name = ""$base""`r`nAttribute VB_GlobalNameSpace = False`r`nAttribute VB_Creatable = True`r`nAttribute VB_PredeclaredId = False`r`nAttribute VB_Exposed = False`r`n" + $code }
          }
          '.bas' { $project += "Module=$base; $name`r`n"; if ($code -notlike 'Attribute VB_Name*') { $code = "Attribute VB_Name = ""$base""`r`n" + $code } }
          '.frm' { $project += "Form=$name`r`n" }
          '.ctl' { $project += "UserControl=$name`r`n" }
          '.pag' { $project += "PropertyPage=$name`r`n" }
          '.dob' { $project += "UserDocument=$name`r`n" }
          '.rc' { $project += "ResFile32=""$base.res""`r`n" }
        }
        [IO.File]::WriteAllText("$dir\$name", $code, $utf8)
        if ($name -like '*.rc') { [void](Run "$llvm\llvm-rc.exe" "/C 65001 /FO $base.res $name" $dir '' 30) }
      }
      $project += "Startup=""Sub Main""`r`nName=""Example""`r`nConsole=Yes`r`n"
      if ($shown) { $source = $shown[-1] } else { $source = 'Example.ube'; [IO.File]::WriteAllText("$dir\$source", $project, $utf8) }
    } else { $source = 'Example.bas'; [IO.File]::WriteAllText("$dir\$source", $first.Code.Replace("`n","`r`n") + "`r`n", $utf8) }
    $flags = Attr $first.Tag 'data-flags'
    $exe = if ($flags -match '-address') { 'Example.bin' } elseif ($flags -match '-bare') { 'Example.efi' } else { 'Example.exe' }   # a bare program cannot be an .exe
    $held = $gate.WaitOne(120000)
    try { foreach ($s in $shown) { if ($s -ne $source) { $r = Run $Compiler $s $dir '' 120; if ($r.Code) { "FAIL $id : $s does not compile`n$(Norm $r.Text)"; $bad++ } } }
      $r = Run $Compiler "$source $exe $flags" $dir '' 120 } finally { if ($held) { [void]$gate.Release() } }
    $fails = $first.Tag -match '\bdata-fails\b'
    if ($fails) { if ($r.Code -eq 0) { "FAIL $id : compiles, but should not"; $bad++; continue } }
    elseif ($r.Code -ne 0) { "FAIL $id : does not compile`n$(Norm $r.Text)"; $bad++; continue }
    elseif ($first.Tag -match '\bdata-window\b') { "BUILT $id : has a window, run and look at it yourself ($dir\$exe)"; $ok++; continue }
    else { $r = Run "$dir\Example.exe" (Attr $first.Tag 'data-args') $dir (Attr $first.Tag 'data-input') 20 }
    $real = Norm $r.Text
    if ($Show) { "---- $id (exit code $($r.Code))`n$real" }
    $o = [regex]::Match($text, '(?s)<pre([^>]*\bdata-output="' + [regex]::Escape($x) + '"[^>]*)><code>(.*?)</code></pre>')
    if (!$o.Success) { "FAIL $id : no output on the page`n$real"; $bad++; continue }
    if ($r.Code -eq -1) { "FAIL $id : $real"; $bad++; continue }
    $shown = Norm ([Net.WebUtility]::HtmlDecode($o.Groups[2].Value))
    if ($o.Groups[1].Value -match '\bdata-varies\b' -and $shown) { $ok++; continue }
    if ($shown -ceq $real) { $ok++; continue }
    if ($Fill) {
      $esc = $real.Replace('&','&amp;').Replace('<','&lt;').Replace('>','&gt;'); $g = $o.Groups[2]
      $text = $text.Substring(0, $g.Index) + $esc + $text.Substring($g.Index + $g.Length); $changed = $true
      "FILLED $id`n$real"; $ok++
    } else { "FAIL $id : output differs`n-- page`n$shown`n-- real`n$real"; $bad++ }
  }
  if ($changed) { [IO.File]::WriteAllText($file.FullName, $text, $utf8) }
}
"$ran examples: $ok right, $bad wrong"
if ($bad) { exit 1 }
