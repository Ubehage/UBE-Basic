# SysInfo: what the system tells a program

The events and where they come from are in `vb6-lang/26-system-events.md`. Build a project with `ubec.com PROJECT PROGRAM [-target linux]`.

| Folder | What |
|-----|-----|
| `win/SysInfoWin.ube` | console; sends messages to its own hidden window only: "74 good, 0 bad", then it ends by itself with code 0 |
| `form/SysInfoForm.ube` | SysInfo on forms that are never shown, also in an array and on an MDI form: "16 good, 0 bad" |
| `live/SysInfoLive.ube` | writes every event as it comes, on both systems (arguments: see `SysInfoLive.bas`) |

**`w11/`, in the virtual machine "UBE Build W11" only:** put `SysInfoLive.exe` beside `w11.ps1` and run the script as administrator on the desktop. It
changes real things (clipboard, clock, colors, fonts, a disk, the monitor) and writes which event must follow. `net.ps1` gives the machine a fixed address;
pull and plug its cable meanwhile (`VBoxManage controlvm ... setlinkstate1 off`): NetworkChanged False and True. Windows sends some notices more than once:
three for each clipboard change of PowerShell, two for each change of the clock.
By hand with `SysInfoLive.exe 120 form`: another resolution (DisplayChanged), Win+Space with the form in front (KeyboardLayoutChanged), suspend and wake,
lock and unlock, a remote session, signing out while it runs (SessionEnding 1, QueryUnload, Unload; with `deny` Windows asks the user).

**`linux/`:** copy everything there and the programs `Live` (from `live/SysInfoLive.ube`), `Leaks` and `Waiting` to `/tmp/si`.

| Script | What |
|-----|-----|
| `kernel.sh`, `cable.sh` | devices, networks, mounts, fonts, battery, a pulled cable; started with `unshare -Urnm bash ...`, so the machine itself does not change |
| `session.sh 10 [deny]` | logind, the desktop's portal and screen saver, played by `logind.py` on a bus of its own |
| `signals.sh` | SIGTERM and SIGHUP; three at once end the program (129) |
| `memory.sh` | LowMemory |
| `Leaks` | descriptors and memory over 400 objects and 50 threads: "good" |
| `start.sh`, then `waiting.sh` | a form that only waits: woken by events, no work in between (needs `clock.so`, see `clock.c`) |
| `start.sh`, then `x1.sh`, `x2.sh` | clipboard, keyboard, screen size, theme, the program in front, glass (`xside.py` plays the other programs) |
