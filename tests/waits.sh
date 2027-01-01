# The standard library waits in one place, Carry.WaitWhile (compiler/DESIGN.md "Forms and threads"): a thread that waits anywhere else does not do what other threads
# want from its forms. This looks for the system's own waits in std-lib, and compares where they are with tests/waits.txt, where each file with such waits has its
# number of them and the reason why they are right.   tests/waits.sh
# It says "waits: as expected", or what changed: use WaitWhile then, or write the reason down.
cd "$(dirname "$0")/.."
words='SysWaitWhile|MsgWaitFor[A-Za-z]*|WaitMessage|WaitForSingleObject[A-Za-z]*|WaitForMultipleObjects[A-Za-z]*|CoWaitFor[A-Za-z]*|WaitOnAddress|usleep|nanosleep|clock_nanosleep|[Cc]?[Pp]oll|ppoll|select|epoll_wait|Sleep|SleepEx|SysThreadWait|pthread_join|pthread_cond_[A-Za-z]*|SYS_FUTEX|GetMessageW|SysDebugWait'
find std-lib -name '*.bas' -o -name '*.cls' -o -name '*.ctl' -o -name '*.frm' | LC_ALL=C sort | xargs awk -v w="(^|[^A-Za-z0-9_])($words)([^A-Za-z0-9_]|\$)" '
    FNR == 1 { if (n) print n, f; n = 0; f = FILENAME }
    { sub(/\r$/, ""); if ($0 ~ /^ *\047/ || /Declare |Select Case| Const /) next; sub(/ \047.*/, ""); if ($0 ~ w) n++ }
    END { if (n) print n, f }' > temp/waits.out
tr -d '\r' < tests/waits.txt | sed 's/:.*//' | diff - temp/waits.out > temp/waits.diff && echo "waits: as expected" && exit 0
cat temp/waits.diff; echo "waits: the library waits in new places (or no more in old ones)"; exit 1
