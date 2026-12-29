# short lines from T2's output: seed, map, pen, first numbers, difference
while(<>){ if(/^seed (\d+) step (\d+) op (\d+) diff (\d+) result (\S+ \S+)/){$h="$1.$2 op $3 diff $4 res $5"} elsif(/^\s+s: (.*)/){@s=split / /,$1} elsif(/^\s+v: (.*)/){@v=split / /,$1;
 $sx=$s[9]?$s[11]/$s[9]:0; $sy=$s[10]?$s[12]/$s[10]:0; print "$h rop $s[0] map $s[6] org $s[7],$s[8] win $s[9],$s[10] view $s[11],$s[12] pen $s[15],$s[16] br $s[18] | @v[0..8] n$v[20] | @v[25..32]\n"} elsif(/\)/){print "   ",substr($_,0,120),"\n"} }
