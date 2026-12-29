# style.pl page...: wording that help/AUTHORING.md asks not to use, as page:line: phrase: context. Code is skipped.
# A hit is a question, not always a fault: the phrase may be meant literally.
my @bad=('gives?( back)?','hands? (over|back|it)','a text(?! (?:box|file|field|editor|adventure|format|window))','texts','signs?','goes on','go on','comes? back','works? out','worked out','takes? away','taken away',
 'carr(y|ies|ied) out','PC','lives?','what the user (wrote|typed)','line of work','rounds?','one time','process number','capital letters?','small letters?',
 'things?','of course','simply','just','easy','easily','stands? still','says so','the usual','by itself','at once','whole story','habits?','goes wrong','went wrong',
 'also when','also if','is looked for','words? of the language','makes? a program','mistakes?','draw(n|s)? again','yes-or-no','colour\w*','promis\w+','the lines','as it should','mostly','now and then');
my $re=join '|',@bad; my $n=0;
for my $f (@ARGV){ open F,"<$f" or die "$f: $!"; local $/; my $t=<F>; close F; my $name=$f; $name=~s/.*help\///;
 $t=~s{(<pre.*?</pre>)}{my $x=$1;$x=~s/[^\n]//g;$x}gse; $t=~s{<code>.*?</code>}{C}gs; $t=~s/<[^>\n]+>//g; my $l=0;
 my $on=0; for(split /\n/,$t){ $l++; while(/\b($re)\b/gi){ my($a,$b)=($-[0],$1); my $s=$a>45?$a-45:0; print "$name:$l: $b: ...".substr($_,$s,110)."\n"; $n++ } } }
print "$n hits\n";
