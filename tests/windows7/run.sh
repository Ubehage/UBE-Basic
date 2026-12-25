#!/bin/bash
# Runs UBE's made programs on Windows 7 x64 in a VirtualBox VM and shows them on its screen: part of the full round of
# tests before a release (since 0.0.302, 2026-12-25). Windows 7 is the oldest Windows at hand, and programs whose
# start-up code needed a newer function did not load there (0xC0000139), which no test on a newer Windows can see.
#
# Usage (Git Bash, from anywhere): bash tests/windows7/run.sh <ube.com> <work folder>
#   <ube.com>      the compiler to test, with its std-lib in its own folder or one folder up
#   <work folder>  where the programs, the job's files, the screenshots and results.txt go (made when missing)
# Settings (environment): VM, the VM's name (default "Windows 7 x64 SP1 Updated"); VMTEST, the PowerTools workspace's
# tools/vmtest (default: the folder above the repository, then tools/vmtest); DESKTOP_WAIT, the seconds the desktop may
# take after Windows' kernel started (default 60); DVD_CTL and DVD_PORT, the controller and port of the VM's DVD drive
# (default SATA and 1, as vmjob.sh).
#
# What it needs:
# - Git Bash (bash, sed, perl, cygpath, base64) and VirtualBox in C:\Program Files\Oracle\VirtualBox.
# - The workspace's tools/vmtest: its vmjob.sh hands the job to the VM on a DVD image (with its run.cmd and lib.ps1),
#   types the job's start (Win+R, d:\run.cmd) through the virtual keyboard and reads the results back as guest
#   properties (/PT/*). See tools/vmtest/README.md.
# - The VM "Windows 7 x64 SP1 Updated" (6 processors, 6 GB): Windows 7 SP1 x64 with its updates, PowerShell 2, an
#   account that logs in by itself, the Guest Additions (VBoxControl for the guest properties; the "Desktop
#   Integration" facility tells when the desktop is there), a DVD drive (on its SATA controller, port 1, unless
#   DVD_CTL and DVD_PORT say otherwise) that Windows calls D:. It is Danish: the Danish keyboard layout (vmjob.sh
#   types ':' and '\' as the Danish layout's keys) and the Danish formats for numbers and dates (all.txt expects 1234,50
#   and "marts").
# - The VM off (the script takes a snapshot, restored and deleted at its end), and room in the VM budget: all running
#   VMs together at most 24 processors and 24 GB (UBE CLAUDE.md, the owner's limit); the script checks both first.
#
# What it does: takes a snapshot of the VM and starts it, and compiles while Windows starts: thread (case
# addressof-thread-stack-imports: a callback on a thread of its own dives to error 28), fallback (case
# addressof-thread-stack-fallback: on Windows 7 both ways to the stack limits are the thread's environment block, so
# there it shows that the program's reading and the start-up code's agree, and that the last error stays as the code
# that called back set it; the proof that the fields are the right ones is the case on Windows 8 and later), all
# (all.bas: as much of the library and the start-up code as one program pulls in) and box (box.bas: a windowed
# program whose error opens the error box). When the desktop is there it runs job.ps1 in the VM, takes a screenshot at
# each step job.ps1 marks "shown" (the console with the programs' output: console-shown.png; the error box:
# box-shown.png), then turns the VM off, restores the snapshot and deletes it. The job compares each hidden run with
# thread.txt (the case's output), fallback.txt and all.txt here, and reads the box's title and text and closes it with
# its button. LOOK at the screenshots: what they show is what a user sees. Exit code: 0 when every line of the
# results says PASS; 1 when a check, a compile or a wait failed (then with a screenshot of the VM's screen); 2 when it
# could not start (usage, the VM not off, the budget, no snapshot).
#
# Every wait prints what it waits for every 15 s and has a time limit; at the limit it takes a screenshot, says what
# did not come, turns the VM off, restores the snapshot and ends with exit 1. If the script is stopped (Ctrl+C, a
# kill, or an exit of its own) after it began to take the snapshot and before its end, it turns the VM off, restores the
# snapshot, deletes it and says so; stopped while it does that at its end, it says so and does it again. Seen on 2026-12-25: in 2 of 9 boots Windows 7 reset itself about 2.4 s after its
# kernel started (VBox.log "Reset initiated through MSR") and came up in Startup Repair; the cause is not proven (not
# the disc change, not the guest properties). The desktop wait then ends at its limit, and the script says so and
# restores the snapshot. In the boots that worked the kernel
# started about 7.4 s after power-on (VBox.log "GIM: HyperV: Guest OS reported ID") and VBoxTray, which comes with
# the desktop, about 9 s after that, so 60 s from the kernel's start is Windows' 60 s rule with room to spare.
# It takes about 3 minutes.
export MSYS2_ARG_CONV_EXCL="*"
here="$(cd "$(dirname "$0")" && pwd)"; repo="$(cd "$here/../.." && pwd)"
compiler="$1"; work="$2"
[ -n "$compiler" ] && [ -n "$work" ] || { echo "Usage: bash tests/windows7/run.sh <ube.com> <work folder>"; exit 2; }
VM="${VM:-Windows 7 x64 SP1 Updated}"; VMTEST="${VMTEST:-$repo/../tools/vmtest}"; DESKTOP_WAIT="${DESKTOP_WAIT:-60}"
DVD_CTL="${DVD_CTL:-SATA}"; DVD_PORT="${DVD_PORT:-1}"
VBM="/c/Program Files/Oracle/VirtualBox/VBoxManage.exe"
[ -f "$VMTEST/vmjob.sh" ] || { echo "No vmjob.sh in $VMTEST (set VMTEST)"; exit 2; }
mkdir -p "$work" || exit 2; work="$(cd "$work" && pwd)"
info() { "$VBM" showvminfo "$1" --machinereadable 2> /dev/null | tr -d '\r'; }
value() { info "$1" | sed -n "s/^$2=\"\{0,1\}\([^\"]*\)\"\{0,1\}\$/\1/p" | head -1; }
state() { value "$VM" VMState; }
now() { date +%T; }
s="$(state)"
[ "$s" = "poweroff" ] || { echo "The VM '$VM' is '$s', not off: another job may use it (or no such VM)"; exit 2; }

# The VM budget: all running VMs (every agent's) together at most 24 processors and 24 GB. Each running VM is asked for
# by its UUID (the last {...} of its line), which no name can be mixed up with.
cpus=$(value "$VM" cpus); mem=$(value "$VM" memory); usedc=0; usedm=0
while IFS= read -r line; do
  [ -n "$line" ] || continue
  uuid="$(printf '%s' "$line" | sed -n 's/.*{\([0-9a-fA-F-]*\)}$/\1/p')"
  c=$(value "$uuid" cpus); m=$(value "$uuid" memory)
  if [ -z "$uuid" ] || [ -z "$c" ] || [ -z "$m" ]; then
    echo "Not started: the running VM of the line '$line' could not be read (UUID '$uuid', processors '$c', memory '$m')"
    exit 2
  fi
  echo "$(now) running: $line, $c processors, $m MB"
  usedc=$((usedc + c)); usedm=$((usedm + m))
done < <("$VBM" list runningvms | tr -d '\r')
echo "$(now) VM budget: running $usedc processors and $usedm MB, '$VM' adds $cpus and $mem MB (limit 24 and 24576 MB)"
if [ $((usedc + cpus)) -gt 24 ] || [ $((usedm + mem)) -gt 24576 ]; then
  echo "Not started: '$VM' would take the running VMs over the budget of 24 processors and 24 GB; try again when others are off"
  exit 2
fi

# Turns the VM off (at most 30 s), restores the snapshot and deletes it. restored: 2 until the snapshot is restored and
# deleted, so a stop on the way (early) does it again; 3 while it closes the job's disc images; 1 when it is done (or
# gave up with a message saying what to do by hand).
restore() {
  restored=2
  echo "$(now) turning the VM off, restoring and deleting the snapshot"
  "$VBM" controlvm "$VM" poweroff > /dev/null 2>&1
  local t0=$SECONDS due=15 s
  while :; do
    s="$(state)"; [ "$s" = "poweroff" ] || [ "$s" = "aborted" ] && break
    if [ $((SECONDS - t0)) -ge 30 ]; then
      "$VBM" controlvm "$VM" screenshotpng "$(cygpath -w "$work/poweroff-timeout.png")" > /dev/null 2>&1
      echo "$(now) the VM did not turn off in 30 s (state '$s'; screenshot $work/poweroff-timeout.png): turn it off, restore and delete the snapshot '$snap' by hand"
      restored=1
      exit 1
    fi
    if [ $((SECONDS - t0)) -ge $due ]; then
      due=$((due + 15)); echo "$(now) waiting for the VM to turn off: $((SECONDS - t0)) s, state '$s'"
    fi
    sleep 1
  done
  # The job's disc comes out of the drive before the restore: a disc still in the drive at the restore stays "in use"
  # by the VM in VirtualBox's list of media until VirtualBox's service restarts (seen 2026-12-25: closemedium refused
  # it for 90 s after the restore, and took it at once when it was taken out first). The drive is the one vmjob.sh
  # puts the disc in (DVD_CTL, DVD_PORT).
  "$VBM" storageattach "$VM" --storagectl "$DVD_CTL" --port "$DVD_PORT" --device 0 --type dvddrive --medium emptydrive > /dev/null 2>&1
  "$VBM" snapshot "$VM" restore "$snap" > /dev/null 2>&1 && "$VBM" snapshot "$VM" delete "$snap" > /dev/null 2>&1 || echo "the snapshot '$snap' could not be restored or deleted: do it by hand"
  # From here the snapshot is done: a stop now must not restore again (it is deleted), only say what may be left.
  restored=3
  # Then the disc image goes out of VirtualBox's list of media (the file stays).
  local d e
  for d in "$work"/job/disc-*.viso; do
    [ -f "$d" ] || continue
    e="$("$VBM" closemedium dvd "$(cygpath -w "$d")" 2>&1)" || echo "$(now) the disc image $d could not be closed ($(echo "$e" | tr -d '\r' | head -1)): close it by hand"
  done
  echo "$(now) VM '$VM' is $(state)"
  restored=1
}
# Stops after a failure with the VM running: a screenshot of its screen, the reason, the VM off and restored, exit 1.
stop() {
  "$VBM" controlvm "$VM" screenshotpng "$(cygpath -w "$work/$1.png")" > /dev/null 2>&1 && echo "screenshot $work/$1.png"
  echo "$(now) FAILED: $2"
  restore
  exit 1
}
# When the script ends early (Ctrl+C, a kill, an exit of its own) after it began to take the snapshot and before restore
# finished: the watcher stopped, the VM off, the snapshot restored and deleted (when it was taken), and a line that says
# so. Stopped inside restore (its wait for the VM to turn off), it runs restore again from the start.
snap=""; restored=0; watcher=""
early() {
  trap - INT TERM EXIT
  [ -n "$watcher" ] && kill "$watcher" 2> /dev/null
  if [ -n "$snap" ] && [ "$restored" -eq 2 ]; then
    echo "$(now) the script was stopped ($1) while it turned the VM off and restored the snapshot '$snap': it does that again"
    restore
  elif [ "$restored" -eq 3 ]; then
    echo "$(now) the script was stopped ($1) while it closed the job's disc images (the snapshot is already restored and deleted): close any disc-*.viso under $work/job still in VirtualBox's media list by hand"
  elif [ -n "$snap" ] && [ "$restored" -eq 0 ]; then
    echo "$(now) the script was stopped ($1) before the job finished: the VM goes off and its snapshot '$snap' is restored and deleted"
    if "$VBM" snapshot "$VM" showvminfo "$snap" > /dev/null 2>&1; then
      restore
    else
      "$VBM" controlvm "$VM" poweroff > /dev/null 2>&1
      echo "$(now) the snapshot '$snap' was not taken; VM '$VM' is $(state)"
    fi
  fi
}
trap 'early "interrupted"; exit 130' INT
trap 'early "terminated"; exit 143' TERM
trap 'early "it ended early"' EXIT

snap="tests-windows7 $(date +%Y%m%d-%H%M%S)"
"$VBM" snapshot "$VM" take "$snap" --description "taken by UBE's tests/windows7/run.sh; restored and deleted at its end" > /dev/null 2>&1 || { echo "no snapshot"; snap=""; exit 2; }
echo "$(now) snapshot '$snap' taken; starting the VM"

"$VBM" startvm "$VM" --type headless > /dev/null || { echo "the VM did not start"; "$VBM" snapshot "$VM" delete "$snap" > /dev/null 2>&1; snap=""; exit 2; }
started=$SECONDS
log="$(cygpath -u "$(value "$VM" LogFldr | sed 's/\\\\/\\/g')")/VBox.log"

echo "$(now) compiling with $compiler while the VM starts"
fail=0
compile() { "$compiler" "$(cygpath -m "$1")" "$(cygpath -m "$work/$2.exe")" > "$work/$2-compile.txt" 2>&1 || { echo "compile of $2 failed:"; cat "$work/$2-compile.txt"; fail=1; }; }
# thread, fallback and all are made console programs (a project with Console=Yes), so cmd shows their output and waits
# for their exit code; a .bas alone makes a windowed program, whose output a cmd window never shows.
console() { printf 'Type=Exe\r\nConsole=Yes\r\nModule=Program; %s\r\nStartup="Sub Main"\r\n' "$(cygpath -m "$1")" > "$work/$2.ube"; compile "$work/$2.ube" "$2"; }
console "$repo/tests/cases/addressof-thread-stack-imports/Program.bas" thread
console "$repo/tests/cases/addressof-thread-stack-fallback/Program.bas" fallback
console "$here/all.bas" all
compile "$here/box.bas" box
[ $fail -eq 0 ] || stop compile-failed "a program did not compile"

# The desktop: the Guest Additions' Desktop Integration facility 50 (Active) or 800 (Failed, also with the desktop
# there; tools/vmtest/vmjob.sh), at most DESKTOP_WAIT seconds after the kernel's start (the first "Guest OS reported
# ID" line of VBox.log, in seconds since power-on), and the kernel within 30 s of power-on.
desk() { info "$VM" | sed -n 's/^GuestAdditionsFacility_VirtualBox Desktop Integration=\([0-9]*\),.*/\1/p'; }
kernel=""; last=-15
while :; do
  ds="$(desk)"; [ "$ds" = "50" ] || [ "$ds" = "800" ] && break
  t=$((SECONDS - started))
  if [ -z "$kernel" ]; then
    kernel="$(sed -n 's/^\([0-9]*\):\([0-9]*\):\([0-9]*\)\.[0-9]* GIM: HyperV: Guest OS reported ID.*/\1 \2 \3/p' "$log" 2> /dev/null | head -1 | (read h m s2 && echo $((10#$h * 3600 + 10#$m * 60 + 10#$s2))))"
    [ -n "$kernel" ] && echo "$(now) Windows' kernel started ${kernel} s after power-on"
  fi
  if [ $((t - last)) -ge 15 ]; then
    last=$t; echo "$(now) waiting for the desktop: ${t} s since power-on, VM '$(state)', kernel ${kernel:-not started yet}${kernel:+ s}, desktop facility status '${ds:-none}'"
  fi
  if [ -z "$kernel" ] && [ $t -ge 30 ]; then stop no-kernel "Windows' kernel did not start in 30 s after power-on (VBox.log $log)"; fi
  if [ -n "$kernel" ] && [ $t -ge $((kernel + DESKTOP_WAIT)) ]; then
    stop no-desktop "no desktop ${DESKTOP_WAIT} s after the kernel's start (${t} s after power-on; desktop facility status '${ds:-none}'); look at the screenshot (Startup Repair: an early reset)"
  fi
  sleep 3
done
echo "$(now) desktop there $((SECONDS - started)) s after power-on (kernel at ${kernel:-?} s), facility status '$ds'"

# Screenshots at the job's "shown" steps (and "missing"); ends at "results" or after 10 minutes. It prints each new step
# and, every 15 s, the step it is at.
(
  say() { echo "$*"; echo "$*" >> "$work/watch.log"; }
  laststep=""; t0=$SECONDS; tick=$SECONDS
  while [ $((SECONDS - t0)) -lt 600 ]; do
    s=$("$VBM" guestproperty get "$VM" /PT/step | sed -n 's/^Value: //p' | tr -d '\r')
    if [ "$s" != "$laststep" ]; then
      laststep="$s"; tick=$SECONDS; say "$(now) step [$s]"
      case "$s" in *shown*|*missing*) sleep 2; n=$(echo "$s" | cut -d' ' -f2- | tr ' ' '-'); "$VBM" controlvm "$VM" screenshotpng "$(cygpath -w "$work/$n.png")" > /dev/null 2>&1 && say "screenshot $work/$n.png";; esac
      case "$s" in *results*) exit 0;; esac
    elif [ $((SECONDS - tick)) -ge 15 ]; then
      tick=$SECONDS; say "$(now) the job is at step [${s:-not started yet}]"
    fi
    sleep 2
  done
  say "$(now) watch: no results step in 10 minutes"
) &
watcher=$!

"$VBM" guestproperty delete "$VM" /PT/step > /dev/null 2>&1
VM="$VM" DVD_CTL="$DVD_CTL" DVD_PORT="$DVD_PORT" VMJOB_DIR="$work/job" SHOTS="$work" VMJOB_WAIT=100 BOOT_WAIT=30 bash "$VMTEST/vmjob.sh" ubewin7 "$here/job.ps1" \
  thread.exe="$work/thread.exe" fallback.exe="$work/fallback.exe" all.exe="$work/all.exe" box.exe="$work/box.exe" \
  thread.txt="$repo/tests/cases/addressof-thread-stack-imports/output.txt" fallback.txt="$here/fallback.txt" all.txt="$here/all.txt" \
  > "$work/results.txt" 2>&1
code=$?
# The watcher ends at the "results" step, which comes before the results: give it 30 s, then stop it.
for i in $(seq 1 30); do kill -0 $watcher 2> /dev/null || break; sleep 1; done
if kill -0 $watcher 2> /dev/null; then kill $watcher 2> /dev/null; echo "$(now) the watcher saw no results step (vmjob.sh exit $code): stopped"; fi
cat "$work/results.txt"
[ $code -eq 0 ] || stop job-failed "the job did not end well (vmjob.sh exit $code; its reason above)"
restore
grep -q '^FAIL' "$work/results.txt" && { echo "a check FAILED"; exit 1; }
[ "$(grep -c '^PASS' "$work/results.txt")" -eq 5 ] || { echo "not every check gave PASS"; exit 1; }
echo "all PASS; now look at $work/console-shown.png and $work/box-shown.png"
