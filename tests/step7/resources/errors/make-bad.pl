# make-bad.pl folder: small .res files that are wrong, or clash with what a program has already.
use strict; use warnings; my $dir = shift;
sub id { my $n = shift; $n =~ /^#(\d+)$/ ? pack('vv', 0xFFFF, $1) : pack('v*', (map { ord } split //, $n), 0) }
sub res { my ($type, $name, $lang, $data) = @_; my $h = id($type) . id($name); $h .= "\0\0" while length($h) & 3;
    my $o = pack('VV', length($data), length($h) + 24) . $h . pack('VvvVV', 0, 0x1030, $lang, 0, 0) . $data; $o .= "\0" while length($o) & 3; $o }
sub put { my ($name, $d) = @_; open my $f, '>:raw', "$dir/$name.res" or die; print $f $d; close $f }
my $z = pack('V8', 0, 32, 0xFFFF, 0xFFFF, 0, 0, 0, 0);
my $good = res('#10', '#1', 0, 'hello');
my $img = pack('VVVvvVVVVVV', 40, 32, 64, 1, 1, 0, 0, 0, 0, 0, 0) . "\0\0\0\0\xFF\xFF\xFF\0" . ("\xAA" x 128) . ("\0" x 128);
my $grp = sub { pack('vvv', 0, 1, 1) . pack('CCCCvvVv', 32, 32, 2, 0, 1, 1, length $img, shift) };
put 'good', $z . $good;
put 'icon1', $z . res('#3', '#1', 0, $img) . res('#14', '#1', 0, $grp->(1));
put 'icon1l', $z . res('#3', '#1', 1033, $img) . res('#14', '#1', 1033, $grp->(1));
put 'img30001', $z . res('#3', '#30001', 0, $img) . res('#14', '#5', 0, $grp->(30001));
put 'ver', $z . res('#16', '#1', 1033, 'not a version');
put 'verother', $z . res('#16', '#1', 1030, 'not a version');
put 'manifest', $z . res('#24', '#1', 1033, '<?xml version="1.0"?><assembly xmlns="urn:schemas-microsoft-com:asm.v1" manifestVersion="1.0"></assembly>');
put 'twice', $z . $good . res('#10', '#1', 0, 'other');
put 'cut', substr($z . res('#10', '#1', 0, 'hello there, this one is cut'), 0, 80);
put 'text', "This is only text, no resources at all, and it is long enough to be read.\r\n";
put 'empty', '';
put 'nothing', $z;
put 'sixteen', "\xFF\x0A\x00\xFF\x01\x00\x30\x10\x05\x00\x00\x00hello";
put 'nozero', $good;
