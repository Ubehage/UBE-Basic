# Tests of MenuBars, MdiClient and Captions against Windows' own

Each step is done with Windows' own menus or MDICLIENT and with UBE's, on a hidden desktop, and the messages, places, states and pictures are compared.

Put `MenuBench.bas`, `MenuApi.bas`, `MdiBench.bas` and `ThemeParts.bas` in the library's `win-lib` next to the modules under test, with their lines in
`WinLib.ube`. Compile the programs and run them in the virtual machine "UBE Build W11", from a folder (`U:\menus` in the scripts) that also holds a folder
`out`. `t 60 P.exe c14.txt 0` runs one with a time limit; `reg.cmd` runs all the menu cases.

| Program | Compares | Report in `out` |
|-----|-----|-----|
| `P cases 0` | menus from case files `c9` to `c50`; `P3` for `c20` and `c24`, `P5` for `c30` and `c31`, `P6` for `c40` | `p.txt`, `p6.txt` |
| `R first last` | random menus with random mouse and keys, one for each seed | `r<first>.txt` |
| `AP first last` | random calls to the menu functions; `apid.pl` shows the differences | `api.txt` |
| `M cases 7 [show or ours or trace]` | MDI steps from the other case files; `q1` and `q2` with `ours` | `m.txt` |
| `MR first last` | random MDI steps; `sum.pl` shows the differences | `mr<first>.txt` |
| `HC` | what the mouse hits on a caption, for each pixel | `hit.txt` |

Known differences: `c14` m9; `c34` a and b; `da` a and 7 cases of `w1` (only the order of focus messages); `x1` 1 to 3 (Windows' buttons in the menu bar follow
only the real mouse). WM_MENUCHAR for "-" cannot be compared through SendMessage: Windows does not pass it on.
