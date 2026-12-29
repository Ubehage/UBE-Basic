# td.pl file : only the words that differ, Windows' and ours
while(<>){ s/\r?\n//; if(/^N/){$n=$_} if(/^    W (.*)/){$w=$1} elsif(/^    o (.*)/){ my @a=split / /,$w; my @b=split / /,$1; my %b=map{$_=>1}@b; my %a=map{$_=>1}@a; print "$n / $c: W ",join(" ",grep{!$b{$_}}@a)," | o ",join(" ",grep{!$a{$_}}@b),"\n" } elsif(/^\S/){$c=$_} }
