# make.pl FOLDER [vb6] : writes the program NearNames into FOLDER. Every kind of name of a module itself (Private) stands against every kind of public name
# of another module; the name must be the module's own. With vb6: without PerThread and the library's modules, as a .vbp for VB6.
# Own names give 1, those of the other module 2. Contexts: a standard module, a class, a form; and in a copy of std-lib a module and a class.
use strict; my ($dir, $vb6) = @ARGV; $vb6 //= '';
my @far = qw(fn sub prp dcl var arr cst enm typ ent obj); splice @far, 5, 0, 'thr' unless $vb6;
my @near = qw(fn sub prp get let dcl var arr cst enm typ ent udt lva lar lco lud sta par); splice @near, 7, 0, 'thr' unless $vb6;
my %value = map { $_ => 1 } qw(fn prp get dcl var thr arr cst enm);
my $pid = $vb6 ? 'Lib "kernel32" Alias "GetCurrentProcessId" ()' : undef;
sub declare_ { my ($sc, $n) = @_; $vb6 ? "$sc Declare Function $n $pid As Long\n" :
  "#If Linux Then\n$sc Declare Function $n Lib \"libc.so.6\" Alias \"getpid\" () As Long\n#Else\n$sc Declare Function $n Lib \"kernel32\" Alias \"GetCurrentProcessId\" () As Long\n#End If\n" }

# the declarations of the other module: variables first, then procedures
sub far { my ($lib) = @_; my ($d, $p, $s, @c) = ('', '', '');
  for my $n (@near) { for my $f (@far) { my $x = $n . ucfirst $f;
    if ($f eq 'fn') { $p .= "Public Function $x(Optional ByVal N As Long) As Long\n    $x = 2\nEnd Function\n" }
    elsif ($f eq 'sub') { $p .= "Public Sub $x(Optional ByVal N As Long)\n    Hit = 2\nEnd Sub\n" }
    elsif ($f eq 'prp') { $p .= "Public Property Get $x() As Long\n    $x = 2\nEnd Property\nPublic Property Let $x(ByVal V As Long)\n    Hit = 2\nEnd Property\n" }
    elsif ($f eq 'dcl') { $d .= declare_('Public', $x) }
    elsif ($f eq 'var') { $d .= "Public $x As Long\n"; $s .= "    $x = 2\n" }
    elsif ($f eq 'thr') { $d .= "Public PerThread $x As Long\n"; $s .= "    $x = 2\n" }
    elsif ($f eq 'arr') { $d .= "Public $x(3) As Long\n"; $s .= "    $x(0) = 2: $x(1) = 2\n" }
    elsif ($f eq 'cst') { $d .= "Public Const $x As Long = 2\n" }
    elsif ($f eq 'enm') { $d .= "Public Enum En_$x\n    $x = 2\nEnd Enum\n" }
    elsif ($f eq 'typ') { $d .= "Public Type $x\n    A As Integer\nEnd Type\n" }
    elsif ($f eq 'ent') { $d .= "Public Enum $x\n    Far_$x = 2\n    A_$x = 2\nEnd Enum\n" }
    elsif ($f eq 'obj') { push @c, $x }
  } } return ($d, $p, $s, @c) }

# the module's own declarations, and a Sub for each pair
sub near { my ($bas) = @_; my ($d, $p, $calls) = ('', '', '');
  for my $n (@near) { next if $n eq 'thr' && !$bas; for my $f (@far) { my $x = $n . ucfirst $f; my @u; my $loc = ''; my $arg = '';
    if ($n eq 'fn') { $p .= "Private Function $x(Optional ByVal N As Long) As Long\n    $x = 1\nEnd Function\n"; push @u, "$x()", "$x(0)", "0 + $x"; push @u, "1 - (Same(AddressOf $x) - Same(AddressOf NearM.$x))" if $bas && $bas eq 'NearM' && $vb6; push @u, "1 - (AddressOf $x - AddressOf $bas.$x)" if $bas && !$vb6 }
    elsif ($n eq 'sub') { $p .= "Private Sub $x(Optional ByVal N As Long)\n    Hit = 1\nEnd Sub\n"; $loc .= "    Hit = 0: $x: Chk \"$x statement\", Hit\n    Hit = 0: Call $x: Chk \"$x Call\", Hit\n    Hit = 0: $x 5: Chk \"$x argument\", Hit\n" }
    elsif ($n =~ /^(prp|get|let)$/) { $p .= "Private Property Get $x() As Long\n    $x = 1\nEnd Property\n" if $n ne 'let'; $p .= "Private Property Let $x(ByVal V As Long)\n    Hit = V\nEnd Property\n" if $n ne 'get';
      $loc .= "    Hit = 0: $x = 1: Chk \"$x let\", Hit\n" if $n ne 'get' }
    elsif ($n eq 'dcl') { $d .= declare_('Private', $x) }
    elsif ($n eq 'var' || $n eq 'thr') { $d .= ($n eq 'thr' ? 'Private PerThread ' : 'Private ') . "$x As Long\n"; $loc .= "    $x = 0: $x = $x + 1\n"; push @u, 'bump', 'for' }
    elsif ($n eq 'arr') { $d .= "Private $x() As Long\n"; $loc .= "    ReDim $x(1 To 1): $x(1) = 1\n"; push @u, "LBound($x)", "UBound($x)" }
    elsif ($n eq 'cst') { $d .= "Private Const $x As Long = 1\nPrivate Const C2_$x = $x + 0\nPrivate Arr_$x($x) As Long\n"; push @u, "C2_$x", "UBound(Arr_$x)" }
    elsif ($n eq 'enm') { $d .= "Private Enum En_$x\n    $x = 1\n    Next_$x\nEnd Enum\nPrivate Const C2_$x = $x + 0\n"; push @u, "C2_$x", "En_$x.$x", "Next_$x - 1" }
    elsif ($n eq 'typ') { $d .= "Private Type $x\n    A As Long\n    B As Long\nEnd Type\nPrivate Mod_$x As $x\n"; $loc .= "    Dim T As $x\n"; push @u, 'Len(T) - 7', "Len(Mod_$x) - 7" }
    elsif ($n eq 'ent') { $d .= "Private Enum $x\n    Own_$x = 1\nEnd Enum\n"; $loc .= "    Dim T As $x\n    T = Own_$x\n"; push @u, 'T', "$x.Own_$x" }
    elsif ($n eq 'udt' || $n eq 'lud') { $d .= "Private Type T_$x\n    A_$x As Long\nEnd Type\n" . ($n eq 'udt' ? "Private $x As T_$x\n" : ''); $loc .= ($n eq 'lud' ? "    Dim $x As T_$x\n" : '') . "    $x.A_$x = 1\n"; push @u, "$x.A_$x" }
    elsif ($n eq 'lva') { $loc .= "    Dim $x As Long\n    $x = $x + 1\n"; push @u, 'bump', 'for' }
    elsif ($n eq 'sta') { $loc .= "    Static $x As Long\n    $x = 0: $x = $x + 1\n"; push @u, 'bump', 'for' }
    elsif ($n eq 'lar') { $loc .= "    Dim $x() As Long\n    ReDim $x(1 To 1): $x(1) = 1\n"; push @u, "LBound($x)", "UBound($x)" }
    elsif ($n eq 'lco') { $loc .= "    Const $x = 1\n    Const C2 = $x + 0\n    Dim A($x) As Long\n"; push @u, 'C2', 'UBound(A)' }
    elsif ($n eq 'par') { $arg = "ByVal $x As Long"; push @u, 'bump', 'for' }
    # names of the module itself that a local hides: its own procedure or variable of that name
    my $r = $x; $r = "$x(1)" if $n =~ /^(arr|lar)$/; unshift @u, $r unless $n =~ /^(sub|let|typ|ent|udt|lud)$/;
    my $b = ''; my $k = 0; my $dc = $n eq 'dcl';
    for (@u) { $k++;
      if ($_ eq 'bump') { $b .= "    Bump $x: Chk \"$x ByRef\", $x - 8: $x = 1\n" }
      elsif ($_ eq 'for') { $b .= "    For $x = 1 To 3: Next: Chk \"$x For\", $x - 3\n" }
      else { my $v = $dc ? "1 - ($_ = 2)" : $_; $b .= "    Chk \"$x $k\", $v\n" } }
    $p .= "Private Sub Try_$x($arg)\n$loc${b}End Sub\n"; $calls .= "    Try_$x" . ($arg ? ' 1' : '') . "\n";
  } } return ($d, $p, $calls) }

sub put { my ($f, $t) = @_; $t =~ s/\r?\n/\r\n/g; open my $o, '>:raw', "$dir/$f" or die "$f: $!"; print $o $t }
my $head = "VERSION 1.0 CLASS\nBEGIN\n  MultiUse = -1\nEND\nAttribute VB_Name = \"%s\"\nAttribute VB_GlobalNameSpace = False\nAttribute VB_Creatable = %s\nAttribute VB_PredeclaredId = %s\nAttribute VB_Exposed = False\n";
my $tools = "Private Sub Bump(ByRef V As Long)\n    V = V + 8\nEnd Sub\nPrivate Function Same(ByVal V As Long) As Long\n    Same = V\nEnd Function\n";
sub module { my ($name, $d, $p) = @_; "Attribute VB_Name = \"$name\"\nOption Explicit\n$d$p" }
sub chk { my ($o) = @_; "Public Hit As Long\nPublic Count As Long\nPublic Wrong As String\nPublic Where As String\n", "Public Sub Chk(ByVal Name As String, ByVal V As Long)\n    Count = Count + 1\n    If V <> 1 Then Wrong = Wrong & Where & \" \" & Name & \": \" & V & vbCrLf\nEnd Sub\n" }
sub other { my ($name, $d, $p, $s) = @_; my ($v, $c) = chk(); module($name, $v . $d, "$c$p" . "Public Sub SetUp()\n${s}End Sub\n") }

my ($d, $p, $s, @c) = far(); my @mods;
put('NearO.bas', other('NearO', $d, $p, $s)); put("$_.cls", sprintf($head, $_, 'False', 'True') . "Option Explicit\nPublic Far_ As Long\n") for @c;
my ($nd, $np, $nc) = near('NearM');
my $out = $vb6 ? "    Open App.Path & \"\\NearNames.txt\" For Output As #1\n    Print #1, Count & \" checks\"\n    Print #1, Wrong;\n    Print #1, \"end\"\n    Close #1\n" :
  "    Console.Show\n    Console.WriteLine Count & \" checks in the program\": Console.WriteText Wrong\n    Console.WriteLine NearLibrary() & \"end\"\n    Open App.Path & \"/NearNames.txt\" For Output As #1\n    Print #1, Count & \" checks in the program\": Print #1, Wrong;\n    Print #1, NearLibrary() & \"end\"\n    Close #1\n";
put('NearM.bas', module('NearM', $nd, $tools . $np . "Public Sub RunM()\n${nc}End Sub\nSub Main()\n    Dim K As New NearK\n    SetUp\n    Where = \"module\": RunM\n    Where = \"class\": K.RunK\n" . ($vb6 ? '' : "#If WithForm Then\n") . "    Where = \"form\": NearF.RunK\n    Unload NearF\n" . ($vb6 ? '' : "#End If\n") . $out . "End Sub\n"));
($nd, $np, $nc) = near('');
my $inner = "Option Explicit\n$nd$tools$np" . "Public Sub RunK()\n${nc}End Sub\n";
put('NearK.cls', sprintf($head, 'NearK', 'False', 'False') . $inner);
put('NearF.frm', "VERSION 5.00\nBegin VB.Form NearF\n   Caption = \"Near\"\n   ClientHeight = 1500\n   ClientWidth = 3000\nEnd\nAttribute VB_Name = \"NearF\"\nAttribute VB_GlobalNameSpace = False\nAttribute VB_Creatable = False\nAttribute VB_PredeclaredId = True\nAttribute VB_Exposed = False\n$inner");
my $list = "Module=NearM; NearM.bas\nModule=NearO; NearO.bas\nClass=NearK; NearK.cls\n" . join('', map "Class=$_; $_.cls\n", @c);
if ($vb6) { put('NearNames.vbp', "Type=Exe\n${list}Form=NearF.frm\nStartup=\"Sub Main\"\nExeName32=\"NearNames.exe\"\nName=\"NearNames\"\nCompilationType=1\n"); exit }
put('NearNames.ube', "Type=Exe\nName=\"NearNames\"\nStartup=\"Sub Main\"\nConsole=Yes\n$list" . "Library=\"lib\"\n");
put('NearForm.ube', "Type=Exe\nName=\"NearForm\"\nStartup=\"Sub Main\"\nConsole=Yes\nCondComp=\"WithForm = 1\"\n${list}Form=NearF.frm\nLibrary=\"lib\"\n");

# the copy of std-lib (FOLDER/lib) gets two modules and a class that stand against a module of its own
($d, $p, $s, @c) = far(); $p =~ s/Public/Public/g;
put('lib/LibO.bas', other('LibO', $d, $p, $s)); put("lib/$_.cls", sprintf($head, $_, 'False', 'True') . "Option Explicit\nPublic Far_ As Long\n") for @c;
($nd, $np, $nc) = near('LibM');
put('lib/LibM.bas', module('LibM', $nd, $tools . $np . "Private Sub RunM()\n${nc}End Sub\nPublic Function NearLibrary() As String\n    Dim K As New LibK\n    SetUp\n    Count = 0: Wrong = \"\"\n    Where = \"library module\": RunM\n    Where = \"library class\": K.RunK\n    NearLibrary = Count & \" checks in the library\" & vbCrLf & Wrong\nEnd Function\n"));
($nd, $np, $nc) = near('');
put('lib/LibK.cls', sprintf($head, 'LibK', 'False', 'False') . "Option Explicit\n$nd$tools$np" . "Public Sub RunK()\n${nc}End Sub\n");
open my $u, '<:raw', "$dir/lib/UBECore.ube" or die 'no copy of std-lib'; my $t = join '', <$u>; close $u; $t =~ s/\r//g; $t =~ s/^(Module|Class|Internal)=(LibM|LibO|LibK|\w+Obj)\b.*\n//mg;
put('lib/UBECore.ube', $t . "Module=LibM; LibM.bas\nModule=LibO; LibO.bas\nInternal=LibO\nClass=LibK; LibK.cls\nInternal=LibK\n" . join('', map "Class=$_; $_.cls\nInternal=$_\n", @c));
