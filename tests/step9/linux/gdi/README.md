Tests of the software GDI (Gdi*.bas, Gdi*.cls): the same random calls go to Windows' GDI (W.bas) and to ours (Gdi.X), then all pixels are compared.
Compile here with `../ubec.com T2.ube T2.exe`; they run on Windows only and open no window. "failed" counts pictures.

- T2 `seed count op depth srcdepth options`: 24 drawing operations (op 0 all). Options: c stretch mode 3, w wide pens, r ROP2, d dashes, n null pen, 6 inside frame, h no brush, s solid brush, i clipping, v mapping, e equal scales, + not mirrored, 0 white ground. OW.bas and OG.bas come from Ops.tmpl (W. or Gdi. in front of the calls).
- X1: regions, SaveDC/RestoreDC, top-down pictures of all depths, GdiWindowDc and the other extras, wrong and old metafile handles.
- H2: handles, wrong use, memory, speed (OldW.bas and OldG.bas from Old.tmpl). H3: 6 threads that share pens, brushes, bitmaps and metafiles.
- M1 `seed count w|e|file op size shown`: metafiles made at random or a file (size 1: as recorded). M11: the same with geometric pens. M12: broken metafiles (f1-f5). M7: points of paths.
- I3, I5: icons. show.pl shortens T2's list of differences.
