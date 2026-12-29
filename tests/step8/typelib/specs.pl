# perl specs.pl folder: writes the texts ("specs") that Write.bas and Oracle.cs make type libraries from.
# small, parts, names, letters: each case the format treats in its own way; many: 340 functions in one interface;
# tiny, empty: next to nothing; foreign: names that code page 1252 does not have (Windows makes "?" of them, so only our own
# reader and Windows' reading are compared); invoke: for calls (Invoke.cs); random00...: mixtures, always the same ones.
use strict; use warnings; no warnings 'redefine';
my $folder = shift or die "folder?\n"; my ($T, @M) = (-1); my $OUT;
sub g { sprintf '%08X-%04X-2222-3333-%012X', ($_[0] * 0x01234567) & 0xFFFFFFFF, $_[0] & 0xFFFF, $_[0] * 7919 }
sub l { print $OUT join("\t", @_), "\r\n" }
sub lib { my ($file, $n, $g, %o) = @_; close $OUT if $OUT; open $OUT, '>:raw', "$folder/$file.txt" or die $!; $T = -1; @M = ();
    l 'lib', $n, g($g), $o{major} // 1, $o{minor} // 0, $o{help} // '', $o{file} // '', $o{ctx} // 0; }
sub type { my ($k, $n, $f, $h) = @_; $T++; l 'type', $k, $n, g(1000 + $T), $f, $h // ''; $M[$T] = -1; $T }
sub mem { my ($t, $n, $id, $inv, $ret, %o) = @_; $M[$t]++; l 'member', $t, $n, $id, $inv, $o{flags} // '0', $ret, $o{help} // '', $o{ctx} // 0; }
sub par { my ($t, $n, $d, $f, $v) = @_; l 'param', $t, $M[$t], $n, $d, $f, $v // ''; }
my $ado = "import\t00000200-0000-0010-8000-00AA006D2EA4\t2\t0\t0\t%CommonProgramFiles%\\System\\ado\\msado20.tlb";

{
lib('small', 'UbeOne', 1, help => 'A small library');
type(4, '_Foo', '10D0', '');
type(5, 'Foo', '2', 'The class Foo');
type(0, 'Colours', '0', '');
type(1, 'Point', '0', '');
type(4, '__Foo', '1090', '');
type(6, 'Alias1', '0', '');
mem(0, 'Run', '60030000', 1, '25', help => 'Runs it');
par(0, 'Count','3','1','');
par(0, 'Colour','*<own:2>','3','3:7');
par(0, 'Txt','*8','3','8:odd');
par(0, 'Result','**<own:0>','A','');
mem(0, 'Size', '60030001', 2, '25', help => '');
par(0, 'Result','*3','A','');
mem(0, 'Size', '60030001', 4, '25', help => '');
par(0, '','3','1','');
l 'const',2,'Red','3:1','';
l 'const',2,'Blue','3:-5','a blue';
l 'const',2,'Big','3:2000000000','';
l 'field',3,'X','3','';
l 'field',3,'Arr','CA(2,3:0)','';
l 'field',3,'Name','8','';
mem(4, 'Done', '1', 1, '24', help => '');
par(4, 'Txt','*8','3','');
l 'alias',5,'<own:3>';
l 'impl',1,0,1;
l 'impl',1,4,3;
}

{
lib('parts', 'Two',50,help=>'x',file=>'C:\\\\Help\\\\two.hlp',ctx=>77,major=>3,minor=>12);
l $ado;
my $a=type(4,'_A','10D0','help A'); my $c=type(5,'A','B'); my $e=type(0,'E1','0'); my $r=type(1,'R1','0'); my $r2=type(1,'R2','0'); my $b=type(4,'_B','10D0'); my $ev=type(4,'__A','1090');
my $al=type(6,'L1','0'); my $al2=type(6,'L2','0'); my $ale=type(6,'L3','0'); my $als=type(6,'L4','0'); my $if=type(3,'IPlain','0');
mem($a,'Prop','60030000',2,'25'); par($a,'Index','3','1'); par($a,'Res','*12','A');
mem($a,'Prop','60030000',4,'25'); par($a,'Index','3','1'); par($a,'','12','1');
mem($a,'Prop','60030000',8,'25'); par($a,'Index','3','1'); par($a,'','12','1');
mem($a,'M1','60030001',1,'25',flags=>'40',ctx=>5); par($a,'p1','*SA(*8)','3'); par($a,'p2','SA(3)','1'); par($a,'p3','*SA(<own:3>)','3');par($a,'E1','*<own:2>','3');par($a,'P5','**<own:0>','3');
mem($a,'M2','60030002',1,'25',help=>'he'); par($a,'a1','*12','13'); par($a,'a2','*SA(12)','1'); l 'paramarray',$a,$M[$a];
mem($a,'E1','60030003',1,'25'); par($a,'m1','*<0:00020400-0000-0000-C000-000000000046>','1'); par($a,'Red','*<1:00000550-0000-0010-8000-00AA006D2EA4>','1');par($a,'x','*<0:7BF80981-BF32-101A-8BBB-00AA00300CAB>','1');
mem($a,'M4','60030004',1,'25',help=>'he',ctx=>9); par($a,'q1','<own:7>','1'); par($a,'q2','<own:8>','1'); par($a,'q3','<own:9>','1'); par($a,'q4','<own:10>','1'); par($a,'q5','*<own:9>','1');par($a,'q6','*SA(<own:0>)','1');par($a,'q7','*SA(*<own:0>)','1');
my $i = 5; for my $v('2:-1','2:32767','2:-32768','11:-1','11:0','17:255','4:1.5','5:1.5','6:-1.5','7:36526.25','8:','8:a','8:ab','8:abc','8:abcd','8:abcdefghij','3:0','3:-1','3:65535','3:67108863','3:67108864','3:33554432','3:1048576','20:5','16:-1','16:5','18:65535','18:1','19:5','19:-1','22:5','22:-1','23:7','23:-1','21:5','20:-5','20:10000000000','10:-2147352572','8:a') { mem($a,"D$i",sprintf('6003%04X',$i),1,'25'); par($a,'o','12','11',$v); $i++ }
mem($b,'M1','60030000',1,'25'); par($b,'P1','3','1'); mem($b,'Only','60030001',1,'25'); par($b,'prop','3','1');par($b,'r1','3','1');
mem($ev,'Evt1',1,1,'24'); mem($ev,'Evt2',2,1,'24');par($ev,'A','3','1');par($ev,'A2','3','1','3:5'); mem($ev,'Evt3',3,1,'24');
l 'const',$e,'Red','3:1','he'; l 'const',$e,'P1','3:2',''; l 'const',$e,'OUTER','3:-1',''; l 'const',$e,'A','3:0',''; l 'const',$e,'red2','3:65536','';
l 'field',$r,'a','17',''; l 'field',$r,'b','5','he';l 'field',$r,'c','CA(<own:4>,3:0,4:-2)','';l 'field',$r,'d','SA(3)','';l 'field',$r,'e','12','';l 'field',$r,'f','*<own:0>','';l 'field',$r,'g','2','';
l 'field',$r2,'a','2',''; l 'field',$r2,'M4','3','';l 'field',$r2,'h1','2','';
l 'alias',$al,'3'; l 'alias',$al2,'<own:3>'; l 'alias',$ale,'<own:2>'; l 'alias',$als,'*SA(8)';
mem($if,'Do','60010000',1,'25'); par($if,'v','3','1');
l 'impl',$c,$a,1; l 'impl',$c,$ev,3; l 'impl',$c,$b,0;
}

{
lib('names', 'Three',90); l $ado;
my $i = 0;
my $a=type(4,'_A','10D0','help A'); my $e=type(0,'E1','0'); my $r=type(1,'R1','0'); my $r2=type(1,'R2','0'); my $e2=type(0,'E2','0');
my $b=type(4,'_B','10D0'); type(0,$_,'0') for 'TC','TF','TM','TP','TFF';
# T type C const F field M method P param, in the order of making
mem($a,$_,sprintf('6003%04X',$i++),1,'25') for 'TM','MC','MM','MF','MFF','MP','MPM';
par($a,$_,'3','1') for 'TP','PC','PF','PM','MM','PFM','MPM';
l 'const',$e,$_,'3:1','' for 'TC','CC','CF','CM','PC','MC','CFM','CP','C';
l 'field',$r,$_,'3','' for 'TF','CF','FF','FM','PF','MF','TFF','F','CFM','PFM','MFF','FP';
l 'field',$r2,$_,'3','' for 'FF','FFM','TFF','MFF';
l 'const',$e2,$_,'3:2','' for 'CC','FFM','FC';
$i = 0; mem($b,$_,sprintf('6003%04X',$i++),1,'25') for 'CM','FM','PM','CFM','FFM','PFM','MM','MPM','M';
par($b,$_,'3','1') for 'CP','FP','MP','P';
mem($a,'V1',60030100,1,'25'); my $n; 
for (2..13,16..23,30,31){ next if $_==15; $n++; par($a,"z$n",$_,1); par($a,"zp$n","*$_",1); par($a,"za$n","SA($_)",1);par($a,"zpa$n","*SA($_)",3); }
mem($a,'V2',60030101,1,'25'); par($a,'y1','*24',1); par($a,'y2','**24',1);par($a,'y3','*25',1);par($a,'y4','**8',1);par($a,'y5','SA(**<own:0>)',1);par($a,'y6','*14',1);par($a,'y7','***8',1);par($a,'y8','SA(14)',1);
mem($a,'V3',60030102,1,'25'); par($a,'x1','<0:66504301-BE0F-101A-8BBB-00AA00300CAB:6>',1); par($a,'x2','*<0:66504301-BE0F-101A-8BBB-00AA00300CAB:6>',1); par($a,'x4','*<0:0BE35203-8F91-11CE-9DE3-00AA004BB851:5>',1);par($a,'x6','<1:0000051B-0000-0010-8000-00AA006D2EA4:0>',1);par($a,'x7','*<1:0000051B-0000-0010-8000-00AA006D2EA4:0>',1);par($a,'x5','*<0:0BE35204-8F91-11CE-9DE3-00AA004BB851:5>',1);
mem($a,'V4',60030103,1,'*8'); mem($a,'V5',60030104,1,'*<own:0>');mem($a,'V6',60030105,1,'SA(8)');
l 'field',$r2,'w1','CA(8,3:1)','';l 'field',$r2,'w2','CA(8,3:1)','';l 'field',$r2,'w3','*CA(8,3:1)','';l 'field',$r2,'w4','CA(*CA(3,1:1),2:5,3:7,6:0)','';
}

{
lib('letters', 'Four',90,help=>'\\u00C6ble \\u20AC \\u0153 \\u0178\\r\\nTwo');
my $a=type(4,'_A','10D0','help \\u00C6\\u00D8\\u00E5'); my $e=type(0,'four','0'); my $e2=type(0,'E2','0'); 
my $i = 0; my @n=('Caf\\u00E9','Cafe','CAF\\u00C9','CAFE','\\u00C6\\u00D8\\u00C5','\\u00E6\\u00F8\\u00E5','Wx','Vx','Yx','Ux','\\u00DCx','ma\\u00DF','mass','\\u0160a','\\u0161A','Sa','\\u0153e','\\u0152E','OEe','\\u017Da','\\u017Ea','\\u0178b','\\u00FFB','\\u00DDb','\\u00FDb','N\\u00F1','n\\u00D1','\\u00B5m','\\u00AA','\\u00D7','\\u00F7','\\u00FEz','\\u00DEZ','\\u0192f','x\\u20ACx','\\u00F0a','\\u00D0A','da','\\u00B2','2','\\u00B9','1','\\u00B3','3','a','\\u00BA','O','\\u00DF','S','\\u00C6','B','under_score','Under_Score','a.b','a b','[x]','{x}','L'x250,'M'x255,'a'x100);
mem($a,'z'.$i,sprintf('6003%04X',$i++),1,'25'),par($a,$_,'3','1') for @n;
$i=300; mem($a,"q$i",sprintf('6003%04X',$i++),1,'25'),par($a,'o','8','11',"8:$_") for '\\u00C6x','\\u20AC','A\\r\\nB',' ','W'x3;
$i=400; mem($a,"r$i",sprintf('6003%04X',$i++),1,'25'),par($a,'o',($_ eq '9:0'?'*<own:0>':'13'),'11',$_) for '9:0','13:0';
l 'const',$e2,"c_$_","3:$i",'h'x($i++) for 1..20;
}

{   # over 300 functions, some of them properties with long lists of parameters, and long names
lib('many', 'Many', 300); my $a = type(4, '_Long', '10D0'); my $c = type(5, 'Long1', '2'); l 'impl', $c, $a, 1;
for my $i (0 .. 339) { my $id = sprintf '6003%04X', $i;
    if ($i % 5 == 0) { for my $inv (2, 4, 8) { mem($a, "Prop$i", $id, $inv, '25'); par($a, "index$_", '3', '1') for 1 .. $i % 7; par($a, $inv == 2 ? 'result' : '', $inv == 2 ? '*12' : '12', $inv == 2 ? 'A' : '1'); } }
    else { mem($a, ($i % 11 ? 'Function' : 'A' . 'bcdefghij' x ($i % 28)) . $i, $id, 1, '25', help => $i % 3 ? '' : "Help $i"); par($a, "argument$_", '*' . (2 + $_ % 6), '3') for 1 .. $i % 60; } } }
{ lib('tiny', 'Tiny', 310); type(0, 'Only', '0'); l 'const', 0, 'One', '3:1', ''; }
{ lib('empty', 'EmptyOne', 320); }
{ lib('foreign', 'F\\u0416', 330, help => 'Help \\u0416 \\uD83D\\uDE00'); my $a = type(4, '_\\u0416\\u042F', '10D0'); my $c = type(5, '\\u0416\\u042F', '2'); l 'impl', $c, $a, 1;
mem($a, '\\u65E5\\u672C', '60030000', 1, '25'); par($a, '\\u0416', '8', '11', '8:\\u0416a'); mem($a, '\\u65E5\\u672D', '60030001', 1, '25'); mem($a, '\\u65E5' x 60, '60030002', 1, '25'); }
{ lib('invoke', 'InvokeLib', 340); my $a = type(4, '_Calls', '10D0'); my $c = type(5, 'Calls', '2'); my $e = type(0, 'Colour', '0'); l 'impl', $c, $a, 1;
l 'const', $e, 'Red', '3:5', '';
mem($a, 'Add', '60030000', 1, '25'); par($a, 'A', '3', '1'); par($a, 'B', '3', '11', '3:-7'); par($a, 'R', '*3', 'A');
mem($a, 'Value', '60030001', 2, '25'); par($a, 'Index', '3', '1'); par($a, 'R', '*12', 'A');
mem($a, 'Value', '60030001', 4, '25'); par($a, 'Index', '3', '1'); par($a, '', '12', '1');
mem($a, 'Texts', '60030002', 1, '25'); par($a, 'T', '*8', '3'); par($a, 'U', '*8', '13', '8:abc'); par($a, 'D', '5', '11', '5:-2.5'); par($a, 'C', '6', '11', '6:-1.5'); par($a, 'F', '11', '11', '11:-1'); par($a, 'S', '4', '11', '4:0.5'); par($a, 'Q', '20', '11', '20:10000000000'); par($a, 'Y', '17', '11', '17:200'); par($a, 'I', '2', '11', '2:-3'); par($a, 'When', '7', '11', '7:2.5'); par($a, 'E', '<own:2>', '11', '3:5'); par($a, 'R', '*8', 'A');
mem($a, 'Me1', '60030003', 1, '25'); par($a, 'O', '*<own:0>', '1'); par($a, 'R', '**<own:0>', 'A');
mem($a, 'Sum', '60030004', 1, '25'); par($a, 'L', '*SA(3)', '3'); par($a, 'V', '12', '11'); par($a, 'R', '*3', 'A');
mem($a, 'Every', '60030005', 1, '25'); par($a, 'First', '3', '1'); par($a, 'Args', '*SA(12)', '1'); par($a, 'R', '*3', 'A'); }

# mixtures
my @simple = (2 .. 8, 11, 12, 14, 17, 20, 3, 3, 8, 8, 12);
sub pick { $_[rand @_] }
for my $n (0 .. 23) { srand(4711 + $n); my $big = 1 + $n % 4;
    lib(sprintf('random%02d', $n), "Random$n", 400 + $n, major => int rand 9, minor => int rand 70000 > 60000 ? 65535 : int rand 9, help => pick('', 'a help text', 'x'), ctx => int rand 3);
    l $ado if $n % 2; my %k; my @kind = (4, 4, 4, 4); push @kind, pick(0, 1, 1, 4, 6, 5, 4, 3) for 1 .. 4 * $big + rand 9; push @kind, 5;
    my @word = map { pick('get', 'Item', 'count', 'X', 'Do', 'Name', 'Value', 'is', 'My', '_') . pick('', 'Of', 'All', '_', 'er') . pick('', 1 .. 30) } 1 .. 40;
    my $case = sub { my $w = pick(@word); pick($w, $w, uc $w, lc $w) };
    my @tk; for (@kind) { my $f = $_ == 4 ? pick('10D0', '10D0', '1090') : $_ == 5 ? pick('0', '2', 'B') : '0'; my $i = type($_, 'T' . ($T + 1) . pick('', @word), $f, pick('', '', 'text ' . int rand 9)); push @{ $k{$_} }, $i; $tk[$i] = [$_, $f]; }
    my $ty; $ty = sub { my ($me, $deep) = @_; my $r = rand;      # records and aliases mean only types before them
        my @ok = grep { ($_ < $me or $me < 0) and $tk[$_][0] =~ /[016]/ } 0 .. $T; my @ob = grep { $tk[$_][0] =~ /[34]/ } 0 .. $T;
        return pick(@simple) if $r < 0.45 or $deep > 2;
        return '<own:' . pick(@ok) . '>' if $r < 0.6 and @ok;
        return '*<own:' . pick(@ob) . '>' if $r < 0.75;
        return 'SA(' . $ty->($me, $deep + 1) . ')' if $r < 0.85;
        return pick('*<0:7BF80981-BF32-101A-8BBB-00AA00300CAB:4>', '*<0:BEF6E003-A874-101A-8BBA-00AA00300CAB:4>', $n % 2 ? '<1:0000051B-0000-0010-8000-00AA006D2EA4:0>' : 9, '*<0:00020400-0000-0000-C000-000000000046:3>') if $r < 0.95 or $me < 0;
        return 'CA(' . $ty->($me, $deep + 1) . join('', map { ',' . int(1 + rand 6) . ':' . int(rand(9) - 4) } 1 .. 1 + rand 3) . ')'; };
    for my $i (0 .. $T) { my ($kd, $f) = @{ $tk[$i] }; my %used;
        if ($kd == 0 or $kd == 1) { for (1 .. 1 + rand 9) { my $w = $case->(); next if $used{ lc $w }++;
            $kd ? l('field', $i, $w, $ty->($i, 0), pick('', '', 'about ' . $w)) : l('const', $i, $w, '3:' . pick(0, 1, -1, int(rand 4e9) - 2e9, int rand 2**27, -2147483648, 2147483647), pick('', '', $w)); } }
        elsif ($kd == 6) { l 'alias', $i, $ty->($i, 1); }
        elsif ($kd == 5) { my @d = grep { $tk[$_][0] == 4 } 0 .. $T; my %in; for (1 .. rand 4) { my $x = pick(@d); l 'impl', $i, $x, $tk[$x][1] eq '1090' ? 2 : 0 if !$in{$x}++; } l 'impl', $i, 0, 1 if !$in{0}; }
        else { my $m = 0; for (1 .. rand 12 * $big) { my $w = $case->(); next if $used{ lc $w }++; my $id = $f eq '1090' ? ++$m : sprintf '6003%04X', $m++; my $late = $f eq '1090';
            my @same; my @inv = $late || rand > 0.3 ? 1 : @{ pick([2], [4], [2, 4], [2, 4, 8], [2, 8]) }; my $value = @inv > 1 && $inv[-1] == 8 ? pick(12, '*<own:0>') : $ty->(-1, 1); my $hide = pick('0', '0', '40');
            for my $inv (@inv) {
                mem($i, $w, $id, $inv, $late ? '24' : '25', flags => $hide, help => pick('', '', 'does ' . $w), ctx => pick(0, 0, int rand 1e6)); my %p = (lc $w => 1); my $opt = 0;
                if ($inv == $inv[0]) { for (1 .. rand 6) { my $q = $case->(); next if $p{ lc $q }++; $opt ||= rand > 0.7;
                    if ($opt) { my ($d, $v) = @{ pick([12, ''], ['*12', ''], [3, '3:' . int(rand 4e9 - 2e9)], ['*3', '3:' . int rand 100], [2, '2:' . int(rand 60000 - 30000)], [11, '11:' . pick(0, -1)], [5, '5:' . pick(0.5, -1e10, 1024.125)], ['*4', '4:-0.25'], [6, '6:922337203685.25'], [7, '7:-1.75'], ['*8', '8:' . pick('', 'a', 'ab', 'abc', 'q' x rand 300)], [17, '17:' . int rand 256], [20, '20:' . pick(-1, 1, '9007199254740993')]) }; push @same, [$q, $d, substr($d, 0, 1) eq '*' ? '13' : '11', $v]; }
                    else { my $d = $ty->(-1, 0); my $ref = rand > 0.5; push @same, [$q, ($ref ? '*' : '') . $d, $ref ? '3' : '1']; } } }
                par($i, @$_) for @same;
                if ($inv > 2) { par($i, '', $value, '1') } elsif (!$late and ($inv == 2 or rand > 0.5)) { par($i, 'outcome', '*' . $value, 'A') } } } } } }
close $OUT;
