# cp.pl file [n] : reports of ListBench, the last lines field by field
my ($f,$n)=@ARGV; open F,$f; my ($w,$k); my @l;
while(<F>){ s/\r?\n//;
 if(/^DIFFER/){ last if $k++>=($n||10); print "$_\n"; next}
 next if /^sequences|^\d+ compared/;
 if(/^  before  : (.*)/){$b4=$1; $b4=~s/ button.*? LIST/ LIST/; print "  before $b4\n";next}
 if(/^  Windows : (.*)/){$w=$1;next}
 if(/^  ours    : (.*)/){ my @a=split / /,$w; my @b=split / /,$1; my ($x,$y)=("","");
 while(@a&&@b&&$a[0] eq $b[0]){shift @a;shift @b} while(@a&&@b&&$a[-1] eq $b[-1]){pop @a;pop @b}
 if(@a==@b){for(0..$#a){ if($a[$_] ne $b[$_]){$x.=" $a[$_]";$y.=" $b[$_]"} }}else{$x="@a";$y="@b"}
 print "  W $x\n  o $y\n";next}
 print "$_\n";
}
