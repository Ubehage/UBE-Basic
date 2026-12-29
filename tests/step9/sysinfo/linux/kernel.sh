# the kernel's notices, in namespaces of its own (nothing of the machine changes): unshare -Urnm bash kernel.sh [udev]
cd /tmp/si; unset DISPLAY; K=${1:-kernel}; export HOME=/tmp/si/home; rm -rf home; mkdir home
[ $K = kernel ] && mount -t tmpfs run /run
mount -t tmpfs mnt /mnt; mkdir /mnt/stick
rm -rf ps; mkdir -p ps/AC ps/BAT0 ps/mouse; echo Mains > ps/AC/type; echo 1 > ps/AC/online; echo Battery > ps/BAT0/type; echo Charging > ps/BAT0/status
echo 1 > ps/BAT0/present; echo 50 > ps/BAT0/capacity; echo 50000000 > ps/BAT0/energy_full; echo 25000000 > ps/BAT0/energy_now; echo 10000000 > ps/BAT0/power_now
echo Battery > ps/mouse/type; echo Device > ps/mouse/scope; echo 3 > ps/mouse/capacity
mount --bind ps /sys/class/power_supply
rm -f SysInfoLive.txt live.out; ./Live ${2:-17} props >> live.out 2>&1 & P=$!
say() { echo "$(date +%T) -- $*" >> live.out; }
sleep 1.5
if [ $K = kernel ]; then
  say network card; ip link add d0 type dummy; sleep .3
  ip addr add 10.9.9.1/24 dev d0; ip link set d0 up; sleep .5
  say route; ip route add default via 10.9.9.2; sleep .7
  say route off and on at once; ip route del default; ip route add default via 10.9.9.2; sleep .7
  say no route; ip route del default; sleep .7
  say ipv6 route; ip -6 addr add fd00::1/64 dev d0; ip -6 route add default via fd00::2; sleep .7
  say card off; ip link del d0; sleep .7
fi
say stick; mount -t tmpfs stick /mnt/stick; sleep .3; umount /mnt/stick; sleep .3
say devices; python3 uevent.py $K ACTION=add SUBSYSTEM=tty DEVNAME=$([ $K = udev ] && echo /dev/)ttyUSB7; python3 uevent.py $K ACTION=add SUBSYSTEM=usb NAME=x
python3 uevent.py $K ACTION=change SUBSYSTEM=block DEVNAME=sr0; python3 uevent.py $K ACTION=remove SUBSYSTEM=tty DEVNAME=ttyUSB7
say one that is not from the kernel; python3 uevent.py alone $P ACTION=add SUBSYSTEM=tty DEVNAME=evil; sleep .3
say battery the same; python3 uevent.py $K ACTION=change SUBSYSTEM=power_supply; sleep .2
say battery alone; echo 0 > ps/AC/online; echo Discharging > ps/BAT0/status;  python3 uevent.py $K ACTION=change SUBSYSTEM=power_supply; sleep .3
say battery nearly empty; echo 1500000 > ps/BAT0/energy_now;  python3 uevent.py $K ACTION=change SUBSYSTEM=power_supply; sleep .3
say fonts folder; mkdir -p home/.local/share; echo > home/.local/share/other; sleep .7; mkdir home/.local/share/fonts; sleep .8
say font; cp /usr/share/fonts/truetype/dejavu/DejaVuSans.ttf home/.local/share/fonts/; sleep .8
say folder in it and font; mkdir home/.local/share/fonts/new;  sleep .8;  cp /usr/share/fonts/truetype/dejavu/DejaVuSans.ttf home/.local/share/fonts/new/; sleep .8
say font gone; rm home/.local/share/fonts/DejaVuSans.ttf; sleep .8
wait $P; echo "rc $?"; cat live.out
