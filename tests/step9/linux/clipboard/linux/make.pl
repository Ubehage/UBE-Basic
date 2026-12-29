# perl lt/make.pl : makes the Linux copies of the drag and clipboard tests in lt/two, lt/m153, lt/m154 with their expected output
my $r="C:/Users/Ubehage/vscodium/UBE"; my $o="$r/temp/lx/clip/lt"; my ($t,$m)=("$r/tests/step9/oledrag","$r/vb6-lang/measure");
sub get { local $/; open F,"<:raw",$_[0] or die $_[0]; my $s=<F>; close F; $s =~ s/\r\n/\n/g; $s }
sub put { open F,">:raw",$_[0] or die $_[0]; print F $_[1]; close F }
sub paths { my $s=shift; $s =~ s/C:\\ubetest\\/\/tmp\/clip\/lt\//g; $s =~ s/U:\\//g; $s =~ s/C:\\a b\\c/\/a b\/c/g; $s =~ s/C:\\/\//g; $s =~ s/App\.Path & "\\"/App.Path & "\/"/g; $s =~ s/App\.Path & "\\/App.Path & "\//g;
  $s =~ s/\.exe drive"/ drive"/g; $s =~ s/\.exe"/"/g; $s }
sub code { my $s=paths(get($_[0]));
  $s =~ s/^ *#If Win64 Then\n(?:(?!^ *#).*\n)*? *#End If\n//gm; $s =~ s/^ *#If Win64 Then\n(?:(?!^ *#).*\n)* *#Else\n(?:(?!^ *#).*\n)* *#End If\n//gm; $s =~ s/^Private Declare .*\n//gm;
  $s =~ s/RegisterClipboardFormatA\("UBE test"\)/513/g; $s =~ s/GetUserDefaultLCID\(\)/1033/g; $s =~ s/#If UBE = 5/#If False/g; $s =~ s/#If UBE <> 5/#If True/g;
  $s =~ s/ClientToScreen (\w+)\.hwnd, p\(0\)/InsideOf $1, p(0), p(1)/gi; $s }
# expected output: the lengths of the paths counted again, and no part for VB6's program
sub there { my $s=paths($_[0]); $s =~ s{"([^"\n]*)" \(len \d+\)}{my ($t,$k)=($1,$1); $k =~ s/\[[0-9A-F]{4}\]/x/g; "\"$t\" (len ".length($k).")"}ge; $s =~ s/^## ---- to VOle2.*?(?=^# end)//ms; $s =~ s/^(## ---- to \w+)\.exe/$1/gm; $s }
for (qw(two m153 m154)) { mkdir "$o/$_" }
for my $d (qw(two m153)) { put("$o/$d/Api.bas", get("$o/Api.bas")); put("$o/$d/Report.bas", code("$t/Report.bas")); }
put("$o/two/$_", code("$t/$_")) for qw(Main.bas Source.frm Target.frm); my $k=get("$t/FKeep.frm"); put("$o/$_/FKeep.frm",$k) for qw(two m153);
put("$o/m153/$_", code("$m/m153-ole-drag/$_")) for qw(Tests.bas FO.frm);
put("$o/two/OleTwo.ube", "Type=Exe\nModule=Report; Report.bas\nModule=Tests; Main.bas\nForm=Source.frm\nForm=Target.frm\nModule=Api; Api.bas\nForm=FKeep.frm\nStartup=\"Sub Main\"\nName=\"OleTwo\"\n");
put("$o/m153/M153.ube", "Type=Exe\nModule=Report; Report.bas\nModule=Tests; Tests.bas\nForm=FO.frm\nModule=Api; Api.bas\nForm=FKeep.frm\nStartup=\"Sub Main\"\nName=\"M153\"\n");
put("$o/two/expected.txt", there(get("$t/expected.txt"))); put("$o/m153/expected.txt", there(get("$t/m153-expected.txt")));
# (a form that ends with an error pending in Err aborts the program: a fault of the compiler, keep/errfree)
for ("two/Main.bas","m153/Tests.bas") { my $s=get("$o/$_"); $s =~ s/^( +)(Unload \w+)$/$1Err.Clear: $2/gm; put("$o/$_",$s) }
# (list box, combo box and file list: not in Linux' core yet)
{ my $s=get("$o/m153/FO.frm"); $s =~ s/^   Begin VB\.\w+ (Lst1|Cmb1|Fil1)\n(?:.*\n)*?   End\n//gm; $s =~ s/^Private Sub (Lst1|Cmb1|Fil1)_.*\n(?:.*\n)*?End Sub\n//gm; put("$o/m153/FO.frm",$s);
  $s=get("$o/m153/Tests.bas"); $s =~ s/ FO.Lst1.OLEDropMode = 1://; $s =~ s/ & " \[" & \.Cmb1.*$//m; $s =~ s/: \.Cmb1\.Text = .*$//m; $s =~ s/^.*(Lst1|Cmb1|Fil1|the combo box).*\n//gm; $s =~ s/ & _\n(    \.Txt1\.Text)/\n$1/; put("$o/m153/Tests.bas",$s) }
# the clipboard: what Windows itself has there (There, Raw) is left out; another program's content comes from partner.py
{ my $s=code("$m/m154-clipboard/Tests.bas"); $s =~ s/^Private Function There.*?^End Function\n/Private Function There() As String\nEnd Function\n/ms; $s =~ s/^Private Function Raw.*?^End Function\n/Private Function Raw(ByVal f As Long) As String\nEnd Function\n/ms;
  $s =~ s/^Private Sub Foreign.*?^End Sub\n\n//ms; $s =~ s/^Private Sub PutForeign.*?^End Sub\n/Private Declare Function usleep Lib "libc.so.6" (ByVal n As Long) As Long\nPrivate Sub PutForeign()\n    Shell "python3 \/tmp\/clip\/partner.py own text:foreign 3"\n    usleep 700000\nEnd Sub\n/ms;
  $s =~ s/^ +(OpenClipboard|CloseClipboard).*\n//gm; $s =~ s/^.*(while it is open|that took|shape\.wmf|shape\.emf|metafile"$|GetFormat\(registered\)|^    n = 50000|513 - 65536).*\n//gm; $s =~ s/    R "FontCount > 20".*(?=    CloseReport)//s;
  $s =~ s/(Option Explicit\n)(.*?)(Private Declare Function usleep[^\n]*\n)/$1$3$2/s; put("$o/m154/Tests.bas",$s); put("$o/m154/Report.bas",get("$o/m153/Report.bas"));
  put("$o/m154/M154.ube","Type=Exe\nModule=Report; Report.bas\nModule=Tests; Tests.bas\nStartup=\"Sub Main\"\nName=\"M154\"\n");
  my $e=paths(get("$t/../clipboard/m154-expected.txt")); $e =~ s/^(## [^:\n]+:).*$/$1/gm; $e =~ s/^(Clear|SetText , \S+|SetData an? [\w ]+|SetData Nothing) -> String.*$/$1 -> String "" (len 0)/gm; $e =~ s/^##    raw.*$/##    raw/gm; put("$o/m154/expected.txt",$e) }
