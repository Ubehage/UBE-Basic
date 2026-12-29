# perl compare.pl folder-of-Windows'-texts folder-of-Check's-texts [names]: compares x.txt with x.own.
# Windows shows programs a dual interface (flag 40) as they call it late: with the functions of what it extends, without
# [retval] parameters and HRESULTs. That is worked out here from the library's own values. In a 32-bit library (sys 1) Windows
# works out sizes and places for 64 bits; there only the places in interfaces are checked, which are twice the stored ones.
use strict; use Encode 'from_to';
my ($w, $o, @only) = @ARGV;
my ($same, $files, $lines) = (0, 0, 0);
sub ref1 { my ($a, $b) = @_;            # Windows' "guid:i4:gGUID" against "guid:i4" or "guid:gGUID"
    return 1 if $a eq $b or $a eq '?';
    my ($g, $i, $t) = split /:/, $a; return ($b eq "$g:$i" or $b eq "$g:$t"); }
sub line { my ($a, $b) = @_;
    return 1 if $a eq $b;
    $a =~ s/ ""$/ -/; $a =~ s/^    param  /    param - /;
    $a =~ s/^    param \S+/    param -/ if $b =~ /^    param - /;    # the name comes from another member with this number
    my @a = split /(<[^>]*>|(?<=impl )\S+)/, $a; my @b = split /(<[^>]*>|(?<=impl )\S+)/, $b;
    return 0 if @a != @b;
    for my $i (0 .. $#a) { my ($x, $y) = ($a[$i], $b[$i]); s/^<|>$//g for $x, $y; return 0 if !ref1($x, $y); }
    return 1; }
sub types { my @t; for (@_) { push @t, [] if /^type /; push @{ $t[-1] }, $_ if @t; } return @t; }
sub late { my ($f, @p) = @_;            # one function of a dual interface as Windows shows it
    $f =~ s/ kind 1 / kind 4 /;
    @p = grep { !(/ flags ([0-9A-F]+)/ and hex($1) & 4) } @p;     # the language (lcid) is given by the caller of Invoke
    if ($f =~ / returns 25 /) {
        my $r = '24';
        if (@p and $p[-1] =~ /^    param \S+ \*(.*) flags ([0-9A-F]+)/ and hex($2) & 8) { $r = $1; pop @p; }
        $f =~ s/ returns 25 / returns $r /; }
    return ($f, @p); }
for my $f (sort glob("$w/*.txt")) {
    my ($n) = $f =~ m~([^/]+)\.txt$~; next if @only and !grep { $n =~ /$_/ } @only;
    open my $A, '<:raw', $f or next; my @a = <$A>;
    open my $B, '<:raw', "$o/$n.own" or do { print "$n: missing\n"; next }; my @b = <$B>;
    s/[\r\n]+$// for @a, @b;
    for (@a) { if (/[\x80-\xff]/) { from_to($_, 'utf8', 'cp1252') } } $files++;
    my $bad = 0; my $sys = $b[0] =~ / sys 1 /;
    my $say = sub { my ($t, $x, $y) = @_; $bad++; print "$n: $t\n  W $x\n  O $y\n" if $bad <= 2; };
    my $test = sub { my ($t, $x, $y) = @_; $lines++;
        if ($sys) { $y =~ s/ vft (\d+)( opt)/' vft ' . $1 * 2 . $2/e; s/ size \d+ align \d+ vft \d+/ /, s/ at \d+/ at/ for $x, $y; }
        $say->($t, $x, $y) if !line($x // '', $y // ''); };
    $a[0] =~ s/ flags ([0-9A-F]+)/sprintf ' flags %X', hex($1) & ~8/e;       # 8: it has a file
    s/[\0 ]"$/"/ for $a[0], $b[0];
    $b[0] =~ s/ flags ([0-9A-F]+)/sprintf ' flags %X', hex($1) & ~8/e;
    $test->('library', $a[0], $b[0]);
    my @x = types(@a); my @y = types(@b);
    $say->('types', scalar @x, scalar @y) if @x != @y;
    for my $i (0 .. $#y) {
        my @p = @{ $x[$i] || [] }; my @q = @{ $y[$i] }; my ($name) = $q[0] =~ /^type (\d+ \S+)/;
        if ($q[0] =~ / kind 4 .*? flags ([0-9A-F]+) .* funcs (\d+)/ and hex($1) & 0x40) {
            my $own = $2; my ($all) = $p[0] =~ / funcs (\d+)/;
            for ($p[0], $q[0]) { s/ flags ([0-9A-F]+)/sprintf ' flags %X', hex($1) & ~0x100/e; s/ size \d+ align \d+ vft \d+ funcs \d+/ /; s/ impls \d+/ / }
            my (@f, @g); my $k = -1;
            for (@p) { next if /^  impl /; $k++ if /^  func /; next if $k >= 0 and $k < $all - $own; push @f, $_; }
            my @one; for (@q, undef) { if (@one and (!defined or !/^    /)) { push @g, late(@one); @one = (); }
                last if !defined; next if /^  impl /; if (/^  func / or @one) { push @one, $_ } else { push @g, $_ } }
            @p = @f; @q = @g; }
        elsif ($q[0] =~ / kind 4 .*? funcs (\d+)/) {       # a place in a table means nothing here
            my $own = $1; my ($all) = $p[0] =~ / funcs (\d+)/; my $k = -1; my @f;
            for (@p) { next if /^  impl /; $k++ if /^  func /; next if $k >= 0 and $k < $all - $own; push @f, $_; }
            @p = @f; @q = grep { !/^  impl / } @q; s/ vft \d+ opt/ vft 0 opt/ for @p, @q;
            s/ size \d+ align \d+ vft \d+ funcs \d+/ /, s/ impls \d+/ / for $p[0], $q[0]; }
        # Windows is asked for names and help by a member's number: the first member of that number answers for all
        my (%help, %names, $id, $n);
        for (@q) {
            if (/^  (?:func|var) \S+ id (\S+) .*?( help [0-9A-F]+ (?:-|".*"))$/) { $id = $1; my $h = $2; $n = 0;
                if (defined $help{$id}) { substr($_, length($_) - length($h)) = $help{$id} } else { $help{$id} = $h } }
            elsif (/^    param (\S+)/) { $n++; my $x = $1; if (defined $names{"$id $n"}) { s/^    param \S+/    param $names{"$id $n"}/ } else { $names{"$id $n"} = $x if $x ne '-' } } }
        my $k = $#p > $#q ? $#p : $#q;
        $test->($name, $p[$_], $q[$_]) for 0 .. $k; }
    $same++ if !$bad; }
print "$files compared, $same the same, $lines lines\n";
