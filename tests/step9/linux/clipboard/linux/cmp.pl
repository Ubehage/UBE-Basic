# perl lt/cmp.pl got expected : compares two outputs of m153 with repeated events folded
sub rd { local $/; open F,"<:raw",$_[0] or die; my $s=<F>; $s =~ s/\r//g; $s =~ s/ \[combo[^\]]*\] \d+,\d+//g; $s =~ s/\nrc \d+\n$/\n/;
  my @o; for (split /\n(?=##|#|   |\w)/,$s) { next if /VB6 meas|Lst1|Cmb1|Fil1|ListBox|combo box|^## the (file )?list|^## a click on a selected item|^##    0$/; s/(over\(-?\d+,\d,\d,)[\d.-]+,[\d.-]+,2\)/$1..,2)/g;
    1 while s/( \S+\([^()]*\)(?: \S+\([^()]*\))?)\1(?= |$)/$1/; s/\n/\\n/g; push @o,$_ } @o }
for my $k (0,1) { open G,">:raw","out/c$k.txt"; print G "$_\n" for rd($ARGV[$k]); close G }
