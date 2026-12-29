# make-res.pl: writes ResUse.res (the resources ResUse.bas reads): every kind LoadResString, LoadResPicture and LoadResData know.
use strict; use warnings;
my $out = '';
sub id { my $n = shift; $n =~ /^#(\d+)$/ ? pack('vv', 0xFFFF, $1) : pack('v*', (map { ord } split //, $n), 0) }
sub res { my ($type, $name, $lang, $data) = @_;
    my $h = id($type) . id($name); $h .= "\0\0" while length($h) & 3;
    $out .= pack('VV', length($data), length($h) + 24) . $h . pack('VvvVV', 0, 0x1030, $lang, 0, 0) . $data;
    $out .= "\0" while length($out) & 3; }
sub strings { my %s = @_; join '', map { my $t = $s{$_} // ''; my @u = unpack 'v*', do { my $x=''; for my $c (map { ord } split //, $t) { $x .= $c > 0xFFFF ? pack('vv', 0xD800 + (($c-0x10000)>>10), 0xDC00 + (($c-0x10000)&1023)) : pack('v', $c) } $x }; pack 'v*', scalar(@u), @u } 0..15 }
# ---- pictures: 37 x 21, every pixel tells its place
my ($W, $H) = (37, 21);
my @pal16 = ([0,0,0],[128,0,0],[0,128,0],[128,128,0],[0,0,128],[128,0,128],[0,128,128],[192,192,192],[128,128,128],[255,0,0],[0,255,0],[255,255,0],[0,0,255],[255,0,255],[0,255,255],[255,255,255]);
sub quad { join '', map { pack 'C4', $_->[2], $_->[1], $_->[0], 0 } @_ }
sub tri { join '', map { pack 'C3', $_->[2], $_->[1], $_->[0] } @_ }
my @pal256 = map { [$_, 255 - $_, ($_ * 7) & 255] } 0..255;
sub rows { my ($w, $h, $bits, $f) = @_; my $d = '';
    for my $y (reverse 0..$h-1) { my $r;
        if ($bits < 8) { $r = pack 'B*', join '', map { sprintf "%0${bits}b", $f->($_, $y) } 0..$w-1 }
        elsif ($bits == 8) { $r = pack 'C*', map { $f->($_, $y) } 0..$w-1 }
        elsif ($bits == 16) { $r = pack 'v*', map { $f->($_, $y) } 0..$w-1 }
        elsif ($bits == 24) { $r = join '', map { my @c = $f->($_, $y); pack 'C3', @c[2,1,0] } 0..$w-1 }
        else { $r = join '', map { my @c = $f->($_, $y); pack 'C4', @c[2,1,0], $c[3] // 0 } 0..$w-1 }
        $r .= "\0" while length($r) & 3; $d .= $r }
    $d }
sub head { my ($w, $h, $bits, $how, $size, $used) = @_; pack 'VVVvvVVVVVV', 40, $w, $h, 1, $bits, $how, $size, 0, 0, $used, 0 }
sub color { my ($x, $y) = @_; ($x * 6 + 20, $y * 12, 255 - $x * 6) }
res '#2', '#101', 0, head($W,$H,1,0,0,0) . quad([255,255,0],[0,0,160]) . rows($W,$H,1, sub { ($_[0] >> 2) + ($_[1] >> 2) & 1 });
res '#2', '#102', 0, head($W,$H,4,0,0,0) . quad(@pal16) . rows($W,$H,4, sub { ($_[0] >> 1) + ($_[1] >> 2) & 15 });
res '#2', '#103', 0, head($W,$H,8,0,0,0) . quad(@pal256) . rows($W,$H,8, sub { ($_[0] * 5 + $_[1] * 9) & 255 });
{ my $d = ''; for my $y (0..$H-1) { $d .= pack('CC', 10, $y * 10) . pack('CC', 5, 200) . pack('CC', $W - 15, 250 - $y * 10) . "\0\0" } $d .= "\0\1";
  res '#2', '#104', 0, head($W,$H,8,1,length($d),0) . quad(@pal256) . $d }
res '#2', '#105', 0, head($W,$H,16,0,0,0) . rows($W,$H,16, sub { my @c = color(@_); ($c[0] >> 3) << 10 | ($c[1] >> 3) << 5 | $c[2] >> 3 });
res '#2', '#106', 0, head($W,$H,24,0,0,0) . rows($W,$H,24, \&color);
res '#2', '#107', 0, head($W,$H,32,0,0,0) . rows($W,$H,32, \&color);
res '#2', '#108', 0, pack('Vvvvv', 12, $W, $H, 1, 4) . tri(@pal16) . rows($W,$H,4, sub { ($_[0] >> 1) + ($_[1] >> 2) & 15 });
res '#2', '#109', 0, head($W,$H,16,3,0,0) . pack('V3', 0xF800, 0x7E0, 0x1F) . rows($W,$H,16, sub { my @c = color(@_); ($c[0] >> 3) << 11 | ($c[1] >> 2) << 5 | $c[2] >> 3 });
res '#2', '#110', 0, head($W,$H,8,0,0,20) . quad(@pal256[0..19]) . rows($W,$H,8, sub { ($_[0] + $_[1]) % 20 });
res '#2', 'PHOTO', 0, head($W,$H,24,0,0,0) . rows($W,$H,24, sub { my @c = color(@_); @c[1,2,0] });
res '#2', '#112', 0, "This is no bitmap, only some text that is long enough.";
# ---- icons and cursors: pictures for each size
my $next = 40;
sub image { my ($w, $bits, $hot) = @_; my $n = $next++; my $f; my $pal = '';
    my $in = sub { my ($x, $y) = @_; my $r = $w / 2; ($x + .5 - $r) ** 2 + ($y + .5 - $r) ** 2 <= $r * $r };
    if ($bits == 32) { $f = sub { my ($x, $y) = @_; $in->(@_) ? (40, 80, 255, 55 + int(200 * $x / $w)) : (0,0,0,0) } }
    elsif ($bits == 1) { $pal = quad([0,0,0],[255,255,255]); $f = sub { $in->(@_) && $_[0] < $_[1] ? 1 : 0 } }
    elsif ($bits == 4) { $pal = quad(@pal16); my $c = $w >= 48 ? 11 : $w >= 32 ? 10 : 9; $f = sub { $in->(@_) ? ($_[0] < $_[1] ? $c : $c - 8) : 0 } }
    else { $pal = quad(@pal256); $f = sub { $in->(@_) ? ($_[0] * 4 + 60) & 255 : 0 } }
    my $d = head($w, $w * 2, $bits, 0, 0, 0) . $pal . rows($w, $w, $bits, $f) . rows($w, $w, 1, sub { $in->(@_) ? 0 : 1 });
    $d = pack('vv', @$hot) . $d if $hot;
    res($hot ? '#1' : '#3', "#$n", 0, $d);
    $hot ? pack('vvvvVv', $w, $w * 2, 1, $bits, length($d), $n) : pack('CCCCvvVv', $w & 255, $w & 255, $bits < 8 ? 1 << $bits : 0, 0, 1, $bits, length($d), $n) }
sub group { my ($name, $hot, @i) = @_; my @e = map { image(@$_, $hot) } @i; res($hot ? '#12' : '#14', $name, 0, pack('vvv', 0, $hot ? 2 : 1, scalar @e) . join('', @e)) }
group '#201', undef, [16,4], [32,4], [48,4];
group '#202', undef, [32,4], [32,32], [32,8];
group '#203', undef, [16,4];
group '#204', undef, [48,32];
group 'APPICON', undef, [32,1];
group '#301', [5,9], [32,1];
group '#302', [3,4], [32,32], [48,32];
group 'HAND', [0,0], [16,4];
# ---- strings: block 7 in three languages, other blocks in one
res '#6', '#7', 0x409, strings(5 => 'English 101', 6 => "English omega \x{3A9} end", 7 => 'Only English 103');
res '#6', '#7', 0x406, strings(5 => 'Dansk 101', 6 => "Dansk omega \x{3A9} end");
res '#6', '#7', 0x407, strings(5 => 'Deutsch 101', 6 => "Deutsch omega \x{3A9} end");
res '#6', '#13', 0x407, strings(8 => 'Nur Deutsch 200', 9 => "Grin \x{1F600} end", 10 => "Two\r\nlines", 11 => "a\0b", 12 => 'x' x 5000);
res '#6', '#14', 0x409, strings(0 => 'English 208');
res '#6', '#14', 0, strings(0 => 'Neutral 208');
res '#6', '#15', 0x809, strings(0 => 'British 224');
res '#6', '#15', 0x407, strings(0 => 'Deutsch 224');
res '#6', '#16', 0x807, strings(0 => 'Schweiz 240');
res '#6', '#16', 0x40C, strings(0 => 'French 240');
res '#6', '#4096', 0, strings(15 => 'Last 65535');
res '#6', '#1', 0, strings(0 => 'Zero', 1 => 'One');
# ---- data
res '#10', '#1', 0, pack 'C*', 1..5;
res '#10', 'NOTES', 0, "Some notes";
res '#10', '#2', 0, '';
res '#10', '#40000', 0, 'forty thousand';
res 'MYDATA', '#1', 0, 'my data 1';
res 'MYDATA', 'NAMED', 0, 'my data named';
res 'MYDATA', '#5', 0x409, 'data English';
res 'MYDATA', '#5', 0x406, 'data Dansk';
res '#256', '#1', 0, 'type 256';
res '#5000', 'ABC', 0, 'type 5000';
res '#4', '#1', 0, 'menu'; res '#5', '#1', 0, 'dialog'; res '#7', '#1', 0, 'fontdir'; res '#8', '#1', 0, 'font';
res '#9', '#1', 0, 'accelerators'; res '#11', '#1', 0, 'messages'; res '#23', '#1', 0, '<html>';
open my $f, '>:raw', $ARGV[0] // 'ResUse.res' or die; print $f pack('V8', 0, 32, 0xFFFF, 0xFFFF, 0, 0, 0, 0), $out; close $f;
