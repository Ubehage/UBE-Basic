open F,"out/fuzz.txt"; my @h; my $bad=0;my$tot=0;
while(<F>){ s/\r?\n//; if(/^\S/){ if(/^N/){@h=();$done=0;$tot++} push @h,$_; next} if(/^    W (.*)/){$w=$1} elsif(/^    o (.*)/){ next if $done++; $bad++; my $o=$1; ($a)=$w=~/told:(.*?) \|/;($b)=$o=~/told:(.*?) \|/; ($a2)=$w=~/\| (.*)/;($b2)=$o=~/\| (.*)/;
 my @p=split / /,$a2; my @q=split / /,$b2; my $d=""; for(0..$#p){$d.=" $p[$_]~$q[$_]" if $p[$_] ne $q[$_]} next if $bad>12; print join(" / ",@h[0,5..$#h]),"\n   W$a\n   o$b\n   $d\n" } }
print "$bad of $tot\n";
