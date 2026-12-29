# the test printers; down.sh takes them away
cd /tmp/print; mkdir -p jobs eve
setsid python3 recv.py 9100 >/dev/null 2>&1 & echo $! > pids
setsid python3 recv.py 9101 >/dev/null 2>&1 & echo $! >> pids
setsid ippeveprinter -p 8631 -d /tmp/print/eve -k -f application/pdf,image/pwg-raster,image/urf -2 "UBE Eve" >eve.log 2>&1 & echo $! >> pids
sleep 2
lpadmin -p ube_raw -E -v socket://localhost:9100 -m raw
lpadmin -p ube_pdf -E -v socket://localhost:9101 -m lsb/usr/cupsfilters/Generic-PDF_Printer-PDF.ppd
lpadmin -p ube_eve -E -v ipp://localhost:8631/ipp/print -m everywhere
lpstat -t
lpadmin -p ube_ps -E -v socket://localhost:9101 -m drv:///sample.drv/zebra.ppd
