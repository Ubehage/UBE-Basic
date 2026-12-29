# NetworkChanged when a cable is pulled and the fixed address keeps its route: unshare -Urnm bash cable.sh
cd /tmp/si; unset DISPLAY; mount -t sysfs sys /sys 2>/dev/null; ip link set lo up; ip link add v0 type veth peer name v1; ip addr add 10.9.9.1/24 dev v0; ip link set v0 up; ip link set v1 up; ip route add default via 10.9.9.2
./Live 8 > cable.out 2>&1 & sleep 2; echo "-- pulled" >> cable.out; ip link set v1 down; sleep 1.5; cat /proc/net/route | cut -c1-40; cat /sys/class/net/v0/operstate; echo "-- in again" >> cable.out; ip link set v1 up; sleep 1.5; wait; cat cable.out
