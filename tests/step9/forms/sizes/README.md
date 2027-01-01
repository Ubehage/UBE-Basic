# Negative widths and heights

`Sizes.vbp` gives every kind of form (a normal one, an MDI child, an MDI form) and every control a negative `Width` and `Height`, by the property and by `Move`, late
bound and early bound, and tells the error and whether the thing changed. It writes `sizes.txt` beside the program. It opens windows: run it in the virtual machines only.

`expected.txt` is what VB6 writes (Windows 11, 2027-01-01); UBE writes the same on Windows and on Linux:

- The property: a value that is negative in whole twips is error 380 (-0.3 and -0.5 are 0). Before, a form took a few negative twips, which are 0 pixels.
- `Move`: every negative width or height is error 5, also -0.3, and nothing moves.
