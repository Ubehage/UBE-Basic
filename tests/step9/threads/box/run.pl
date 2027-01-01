use strict; use Time::HiRes qw(time sleep); my ($n, $lim, $load, @p) = @ARGV; my $busy = 0;
if ($load) { $busy = fork; unless ($busy) { setpgrp; exec './Load', $load } }
for my $p (@p) { for my $i (1 .. $n) { unlink "$p.log"; my $t = time; my $pid = fork; unless ($pid) { setpgrp; open STDOUT, '>', "$p.std"; open STDERR, '>&STDOUT'; exec "./$p" or exit 99 }
  my ($r, $end); while (1) { my $k = waitpid $pid, 1; if ($k == $pid) { $r = $? & 127 ? 'SIGNAL ' . ($? & 127) : $? >> 8; last } if (!$end && -f "$p.log" && `grep -c RESULT $p.log` > 0) { $end = time + 8 } if (time - $t > $lim or $end && time > $end) { $r = $end ? 'NOEND' : 'TIMEOUT'; system "import -window root hang-$p-$i.png 2>/dev/null; gdb -p $pid -batch -ex 'thread apply all bt' > hang-$p-$i.txt 2>/dev/null"; kill 9, $pid; waitpid $pid, 0; last } sleep 0.05 }
  my @g = -f "$p.log" ? do { open my $f, "$p.log"; <$f> } : (); s/[\r\n]+$// for @g; my ($g) = reverse grep /RESULT/, @g;
  printf "== %s run %d code %s %.1f s %s\n", $p, $i, $r, time - $t, $g || '-'; my $k = 0; for (@g) { print "   $_\n" if /WRONG|HANG|ticks|loads|:: / && $k++ < 12 }
  if (-s "$p.std") { open my $f, "$p.std"; print "   std: $_" while <$f> } } }
if ($busy) { kill 9, $busy; waitpid $busy, 0 }
