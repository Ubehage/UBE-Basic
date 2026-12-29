# all ways to open, change and close; one file each, results field by field
my %o=(msg=>"M 335 1 0",mouse=>"P 0 513 0 90 8\nP 0 514 0 90 8",key=>"K 40 0 4");
my %c=(set=>"M 334 2 0",type=>"K 66 98 0",type2=>"K 66 98 0\nK 67 99 0",hover=>"P 2 512 0 10 40",hold=>"P 2 513 0 10 20\nP 2 512 0 10 40",holdx=>"P 2 513 0 10 20\nP 2 512 0 150 40",holdy=>"P 2 513 0 10 20\nP 2 512 0 10 90",btn=>"P 0 513 0 90 8\nP 2 512 0 10 20",down2=>"K 40 0 0\nK 40 0 0\nK 33 0 0");
my %x=(msg=>"M 335 0 0",out=>"P 2 513 0 200 100",box=>"P 2 513 0 90 -10",alt=>"K 38 0 4",enter=>"K 13 13 0",esc=>"K 27 27 0",foc=>"F 0",up=>"P 2 514 0 10 25",upx=>"P 2 514 0 150 25",upy=>"P 2 514 0 10 120");
my ($k,$out)=@ARGV; open A,">$out"; for my $s ("W","M 334 0 0"){ for my $o (sort keys %o){ for $c(sort keys %c){for $x(sort keys %x){
print A join("\n","N $k 0 100 120 0 1 0","M 323 0 0;a","M 323 0 0;b","M 323 0 0;c","M 323 0 0;d",$s,"F 1",split(/\n/,$o{$o}),$c{$c},$x{$x}),"\n"; }}}} close A;
