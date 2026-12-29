# every way of closing after a change and a turn of the wheel: which item is at the top
my @it=map{"M 323 0 0;".chr(97+$_)."x"}0..9; my (@c,@n);
for my $k (2097667,2097666){ for my $cur (-1,2,8){ for my $ch ("","K 40 0 0","M 334 5 0","P 2 512 0 5 20"){ for my $wh ("","M 522 78643200 0","M 522 -78643200 0"){ for my $cl ("K 38 0 4","K 13 13 0","K 27 27 0","M 335 0 0","P 0 513 0 25 1"){
 push @c,"N $k 0 96 78 0 1 0",@it,"F 1","M 334 $cur 0","M 335 1 0",($ch?$ch:()),($wh?$wh:()),$cl; push @n,join("|",$k&3,$cur,$ch,$wh,$cl); }}}}}
open F,">a.txt"; print F "$_\n" for @c; open F,">top.lst"; print F "$_\n" for @n;
