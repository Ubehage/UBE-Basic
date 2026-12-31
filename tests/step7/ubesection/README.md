# The [UBE] section of a project file

VB6 refuses a `.vbp` with a line it does not know, but not a section it does not know. `Section.vbp` has UBE's lines in `[UBE]`; VB6 builds the same
file (without `Console=Yes`, which it does not see).

    ubec Section.vbp Section.com

- a warning: `Section.vbp(19): warning: UBE-Basic has no line Consoles= in a project file`
- `Section.com` prints `a console program from a project that VB6 opens: Section 2.6`: a line of the section goes before the same line above it, and
  the lines of all other sections are not read.
- `BadSection.vbp`: `BadSection.vbp(17): error: Console takes Yes (a console program) or No (a windowed one), not Maybe`
