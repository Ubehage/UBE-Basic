# Printing on Linux: tests

Only in the virtual machine, folder `/tmp/print`. `up.sh` makes the queues `ube_raw`, `ube_pdf`, `ube_eve` and `ube_ps`; `recv.py` is their printer and
puts each job into `jobs/`; `down.sh` takes everything away. Look at the pages with `pdftoppm -r 80 -png`, check them with `gs -sDEVICE=nullpage`.

| Program | Run | What must be seen |
|-----|-----|-----|
| `Drawing` | `./Drawing` (pictures beside it) | texts, lines, fills, shapes, pictures, the 16 drawing modes, fonts; the metafiles need `GdiMeta.bas` |
| `Calls` | `./Calls` | pens, brushes, clipping, the light blue frame three times (copied, inverted) |
| `Settings` | `./Settings ube_pdf p9 o2 n2 P` | page and settings as told: a red frame along the edges |
| `Papers` | `./Papers ube_pdf` | each paper with its true size (1 is 8.50 x 11.00 in) |
| `TwoPrinters` | `./TwoPrinters` | `results.txt` as the expected one of `tests/step9/printer`, but for names, papers and the count |
| `Threads` | `./Threads`, `./Threads 1000` | 20 documents of 20 pages, 0 failures; 1000 pages without more memory |
| `Errors` | `./Errors` | error 482 at `EndDoc` for a printer that rejects or is gone, 380 for a paper it does not have |
| `Server` | `python3 fake.py chunks f.sock &`, `CUPS_SERVER=$PWD/f.sock ./Server` | `chunks`, `auth`: prints; `close`, `junk`, `cut`: error 484, 482; `hang`: the same after 30 s |
