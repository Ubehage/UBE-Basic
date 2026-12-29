# facts.pl olddir page...: what the old version of a page has and the new one lacks: numbers, code words, links, ids, programs.
# Each line must have a reason (moved, corrected, a slip of wording); facts must not disappear by accident.
my $old=shift; my $n=0;
sub parts{ my $t=shift; my %h; while($t=~m{<pre([^>]*)>(.*?)</pre>}gs){my($a,$c)=($1,$2); if($a=~/data-(example|output)/){ $c=~s/\s*'[^\n"]*$//mg if $a=~/example/; $c=~s/[ \t]+$//mg; $h{"program/output: ".substr($c,0,60)."#".unpack('%32C*',$c)}=1 }}
 my $p=$t; $p=~s{<pre.*?</pre>}{ }gs; $h{"id: $1"}=1 while $p=~/\bid="([^"]+)"/g; $h{"link: $1"}=1 while $p=~m{href="(?:\.\./|/)*([^"#]+)}g; $h{"code: $1"}=1 while $p=~m{<code>(.*?)</code>}gs;
 $p=~s/<[^>]+>/ /g; $h{"number: $1"}=1 while $p=~/(?<![\w.])(\d[\d,.]*\d|\d)(?!\w)/g; \%h }
for my $f (@ARGV){ my($r)=$f=~m{help/(.*)}; $r=$f unless $r; my @t; for my $g ("$old/$r",$f){ open F,"<$g" or die "$g: $!"; local $/; my $x=<F>; close F; $x=~s/.*<!-- body -->//s; $x=~s/<!-- \/body -->.*//s; push @t,$x }
 my($a,$b)=(parts($t[0]),parts($t[1])); for(sort keys %$a){ next if $b->{$_}; s/\n/ /g; print "$r: lost $_\n"; $n++ } }
print "$n lost\n";
