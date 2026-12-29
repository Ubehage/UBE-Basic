open F,"top.lst"; @n=<F>; chomp @n; open F,"out/fuzz.txt"; my $i=-1; my %r;
while(<F>){ if(/^N /){$i++} if(/^\s+([=Wo]).*? (cur\S+ top\S+) .*LIST.*? (caret\S+ anchor\S+)/){ if($1 eq "="){$p{W}=$c{W};$p{o}=$c{o};$c{W}=$c{o}="$2 $3"}elsif($1 eq "W"){$p{W}=$c{W};$c{W}="$2 $3"}else{$p{o}=$c{o};$c{o}="$2 $3"} $r{$i}=[$p{W},$c{W},$p{o},$c{o}]}}
for(0..$#n){ my @a=@{$r{$_}}; print "$n[$_]: $a[0] -> $a[1]".($a[1] ne $a[3]?"   OURS $a[2] -> $a[3]":"")."\n" }
