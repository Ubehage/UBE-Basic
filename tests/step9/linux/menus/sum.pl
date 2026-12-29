# sum.pl out/mrN.txt [skip] : for every failed seed the steps before and the first lines that differ
my (@w,@u,$h,$at); sub out{ return unless $h; my $i=0; $i++ while $i<@w && $i<@u && $w[$i] eq $u[$i]; print substr($h,0,300),"\n   $at\n"; print "   W $w[$_]\n" for $i..($i+1<$#w?$i+1:$#w); print "   U $u[$_]\n" for $i..($i+1<$#u?$i+1:$#u); @w=@u=(); }
while(<>){ s/[\r\n]//g; if(/^FAIL/){out();$h=$_} elsif(/^  after/){$at=$_} elsif(/^   W ?(.*)/){push @w,substr($1,0,230)} elsif(/^   U ?(.*)/){push @u,substr($1,0,230)} elsif(/compared/){out();$h='';print "$_\n"}}
