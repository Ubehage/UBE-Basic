Tests of the text box (EditBox.bas, EditState.cls, EditRows.cls, EditText.cls) against Windows' own EDIT, on a hidden desktop.

- Work folder: `temp/lx/edit`. `Play.bas` and `ProbeW.bas` stand in its `std-lib/win-lib` (as modules in WinLib.ube), the programs and the .sh files in its `probe`.
- `bash probe/run.sh E cmp temp/lx/edit/out/h4.txt [pic|scr]` compiles E.bas and plays a script (`keep/scripts`, copied to `out`) on both controls;
  `show` prints what Windows does (`ours`: what ours does). pic: WM_PRINT pictures too, scr: what stands in the window. `ex.sh` is the same without compiling.
- `bash probe/par.sh 95000 4000 40 makzt sapkzlt "mazktlc pic"`: random scripts, seeds from 95000, 40 steps each, a run for each kind (letters: see Generate in E.bas).
  "parts ended": Windows' own control ended the program (it fails now and then in such scripts). T=seconds, H=lines shown.
- Clipboard: always the pretended one (EditPretend); Play.bas refuses the keys and messages that use it, but for ours in a script that begins with `clip ...` (clip.txt: `show ... ours`).
- Menus.bas: the menu, with keys and pictures. Destroy.bas: programs that destroy or change the box in its events, and odd numbers in messages.
  Speed.bas: times in a big text, both controls (`bash probe/run.sh Speed 5000000`).
