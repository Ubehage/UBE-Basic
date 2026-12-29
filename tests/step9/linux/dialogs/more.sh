echo "== copy"; ./Mc h/16419 2>&1 </dev/null & sleep 1; ./xt "K 37; k 54; L 37; w 300; k 9; w 300"; echo
echo "== the X of the window (No+Cancel), then with the mouse on No"; ./M1 s/3 & sleep 1; wmctrl -c Styles; sleep 0.3; pkill -x M1; wait; ./M1 s/4 & sleep 1; wmctrl -c Styles; sleep 0.5; wmctrl -l; xprop -id $(wmctrl -l | grep Styles | cut -d" " -f1) _MOTIF_WM_HINTS _NET_WM_STATE _NET_WM_WINDOW_TYPE WM_TRANSIENT_FOR _NET_WM_PID; ./xt "m 640 457; w 100; d 1; w 100; u 1; w 300"; sleep 0.3; pkill -x M1; wait
echo "== place"; ./M1 inpos & sleep 1; xwininfo -name M1 | grep -E "Corner|Absolute|Width|Height"; xprop -id $(wmctrl -l | grep M1 | cut -d" " -f1) WM_NORMAL_HINTS _NET_FRAME_EXTENTS; ./xt "k 9"; sleep 0.3; pkill -x M1; wait
echo "== system modal"; ./M1 s/4096 & sleep 1; xprop -id $(wmctrl -l | grep Styles | cut -d" " -f1) _NET_WM_STATE; ./xt "k 9"; sleep 0.3; pkill -x M1; wait
echo "== unattended"; DISPLAY= ./Una; echo rc $?; cat una.txt; ls -la *.log ~/*.log /tmp/*.log 2>/dev/null; journalctl --user -n 5 --no-pager 2>/dev/null | grep -i una
echo "== shell"; ./K1 "Q=xed /tmp/dialogs/a1.txt/S=q"; pkill -x xed
