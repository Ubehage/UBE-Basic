local $/; $_=<>; s/\r//g;
for(split /\n(?=seed)/){ my($h,$r)=split /\nW /,$_,2; print "$h\n"; next unless $r; my($w,$u)=split /\nU /,$r; my @w=split /\n/,$w; my @u=split /\n/,$u;
 for my $k(0..4){ my @a=split /(?= \()/,$w[$k]; my @b=split /(?= \()/,$u[$k]; for(0..$#a){print "  menu $k W$a[$_]\n  menu $k U$b[$_]\n" if $a[$_] ne $b[$_]}}}
