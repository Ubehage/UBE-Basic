# Icons

`#Set ICON="file"` in a program of a single `.bas` file, with every kind of file that it takes:

    bash tests/step7/icons/check.sh builds/ubec.com temp/icons        (the folder must exist)

It prints `ok` or `WRONG` for each. The programs must be looked at as well, for example in Explorer with large icons: all show UBE's cube, `b1` in
black and white, `grey` in greys, `palette4` in its own test colors, and the PNG files with alpha have nothing around the cube.

| File | Kind |
|-----|-----|
| `alpha100.png`, `mac.icns` | a PNG of 100 x 100, alone and in a Mac icon file |
| `rgba-laced`, `rgba16`, `rgb-see`, `grey-alpha`, `grey2-stored`, `palette4` | PNG: interlaced, 16 bits, one color clear, grey with alpha, grey of 2 bits not packed, a palette |
| `b1` to `b32` | bitmaps of 1 to 32 bits |
| `cursor.cur` | a cursor file |
| `broken.png`, `text.ico` | errors |

UBE's own icon (`std-lib/icon_Ube.ico`) is in every program that is made from a project without an icon: see it with `tests/step11/ide/demo`.
