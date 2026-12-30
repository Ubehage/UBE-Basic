# Tests of Buttons, ScrollBars, Frames, ToolTips and Glyphs against Windows' own

Put `Bench.bas` and `Probe.bas` in the library's `win-lib` (with their lines in `WinLib.ube`), next to the modules under test, and make a folder `out`.
Then `ubec BT.bas out/BT.exe` and run it from the folder that has `out`. All windows are on a hidden desktop. The report goes to `out/<name>.txt`;
its last line tells how many were compared and failed. Numbers after the name are the seeds, from and to.

| Program | Compares | Run |
|-----|-----|-----|
| `BT` | buttons: pictures of every style, state and text | `BT` |
| `BR` | buttons: random messages, keys and mouse | `BR 1 500` |
| `BG` | groups of option buttons | `BG 1 200` |
| `SR` | scroll bar controls: numbers and messages | `SR 1 500` |
| `ST` | scroll bar controls: the mouse | `ST 1 200` |
| `FR` | edges of windows: insets, pictures, hits, for every style | `FR` |
| `FI` | windows' own scroll bars: SetScrollInfo, GetScrollInfo, ShowScrollBar | `FI 1 300` |
| `FM` | windows' own scroll bars: the mouse | `FM 1 200` |
| `TP` | tool tips: size, place, picture (needs the screens' pixels; 2 s each) | `TP 1 50` |
| `TT` | tool tips: when they come and go (about 9 s each) | `TT 1 20` |
| `G3` | glyphs against DrawFrameControl | `G3` |
| `GL` | glyphs at 96 to 192 dots per inch, to look at: `out/gl.bmp` | `GL` |

`ST` and `FM` fail in about 1 of 100 seeds: when the mouse comes back over a held arrow, Windows looks 50 ms later where the real mouse is.
