# Tests of ListBoxes and ComboBoxes against Windows' own

Each sequence of messages, keys and mouse messages runs on Windows' control and then on UBE's; pictures, answers, notifications and state are compared after
every line. The programs run in the virtual machine "UBE Build W11"; only compiling happens elsewhere.

1. Copy the files into a work folder with a folder `out` and set `SH` to the folder that the machine sees as `U:\lists` (`env.sh`). Put `ListBench.bas`,
   `ListFuzz.bas`, `ListPerf.bas` and `Bench.bas` in the test library's `win-lib` next to the modules under test, with their lines in `WinLib.ube`.
2. In the virtual machine: a console that runs `watch2.cmd` from the shared folder.
3. `bash run.sh make` compiles `Fuzz.bas` and copies it there.

| Command | What |
|-----|-----|
| `bash all2.sh`, `bash all3.sh` | everything; the shorter round |
| `bash mx.sh 3` | every way to open, change and close a combo box of a kind (540 sequences) |
| `KIND=combo LIMIT=85 MAX=1 bash par.sh d 1 4000 40 31 0` | random sequences: seeds, steps, level; without KIND list boxes; `EXTRA=ownedit` with UBE's text box |
| `bash big.sh 8 6000 280` | thousands of items, every one compared |
| `bash perf.sh 1000000 100000 280` | the times |
| `bash file.sh rest.txt` | the lines of a file; `perl td.pl out/fuzz.txt` shows only what differs |

Known differences, about 1 of 70 random sequences: the scroll bar or the top item while redrawing is off, after deleting or while the mouse is held; dragging in
an empty open list; CB_RESETCONTENT in owner-drawn boxes without strings. Not imitated: Windows' animated first line when it scrolls by itself, mirrored
columns, LB_DIR (UBE's lists do not use it).

`many/Many.vbp` is an ordinary program with 5000 items in sorted lists, for both systems: it must write `4857 4857 bad 0` and `03145 03144 2984`.
