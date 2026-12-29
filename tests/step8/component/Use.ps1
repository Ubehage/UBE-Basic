param($part = "UbeParts")
$bad = 0; $count = 0
function Check($what, $got, $wanted) { $script:count++; if ("$got" -cne "$wanted") { $script:bad++; "WRONG ${what}: got <$got>, wanted <$wanted>" } }
$g = New-Object -ComObject "$part.Gauge"
$g.Label = "Oil"; Check "Label" $g.Label "Oil"
$g.Value = 12; Check "Value" $g.Value 12
Check "Sum" $g.Sum(1, 2.5, 3) 6.5
Check "Greet" $g.Greet("Ube", 2) "Hello Ube.Hello Ube."
Check "Twin" $g.Twin().Value 24
Check "Numbers" ($g.Numbers(4) -join ",") "0,1,4,9"
try { $g.Fail(5); Check "Fail" "none" "" } catch { Check "Fail" $_.Exception.GetBaseException().Message "Failed with 5" }
$s = New-Object -ComObject "$part.Shelf"
$s.Add(5); $s.Add("six", "k"); $s.Add($g)
Check "Count" $s.Count 3
Check "each" (($s | ForEach-Object { if ($_ -is [__ComObject]) { $_.Label } else { $_ } }) -join ",") "5,six,Oil"
Check "members" (($g | Get-Member -Name Swap).Definition) "void Swap (int, int)"
"PowerShell: $count checks, $bad wrong"
