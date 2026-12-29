cd /tmp/print; for p in ube_ps ube_raw ube_pdf ube_eve; do cancel -a $p; lpadmin -x $p; done
for p in $(cat pids); do kill $p; done; rm -f pids; lpstat -t
