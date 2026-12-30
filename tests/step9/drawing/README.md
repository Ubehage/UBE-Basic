# Drawing, pictures, containers, .frx (step 9.3), control arrays and lists (9.4)

- **run.sh**: compiles the measuring projects m136, m138 to m141 and m144 to m146 with UBE and compares with `expected/`, which was checked against what VB6
  says (their READMEs list what differs on purpose). `Pngs.bas` reads every kind of PNG in `png/`. The forms stay hidden: it runs anywhere.
- **syntax/**: what the compiler says about right and wrong drawing statements; run with
  `bash tests/step9/forms/names/run.sh temp/ubec.com tests/step9/drawing/syntax`. VB6 on the same cases: `vb6-lang/measure/m143-drawing-syntax`.
- What is seen on the screen, the focus and the mouse: `vb6-lang/measure/m142-seen` and, for all the standard controls,
  `m147-seen-controls` (UBE's own words in `../controls/`), in the virtual machine only.
- **fontpic/FontPic.ube**: what only IFont and IPicture have (hFont, AddRefHfont, ReleaseHfont, Clone, IsEqual, SetRatio, SaveAsFile, SetHdc), with a stream
  of its own. It writes `results.txt` in its folder, `fontpic/expected.txt` (the line "Windows' stream" is there on Windows only). With `show` on the command line it stays open: on
  Windows the four texts on the left are drawn by Windows with hFont, and must look as those on the right, which Print draws. VB6 on
  the same: `vb6-lang/measure/m174-ifont-ipicture`. In a virtual machine only.
