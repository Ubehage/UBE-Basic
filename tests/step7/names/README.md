# Own names that the library has too

The nearest definition is meant, always: the program's, then the library's. The library itself keeps using its own, and `VB.Shape`,
`VBA.Left` or `VBA.Collection` reach the library's from the program.

- `OwnNames` (console): Types, Enums, classes, modules, functions, properties and constants with names of the library, among them types
  that VB6 does not have (`LongLong`, `LongPtr`, `Decimal`), functions that the compiler makes itself (`UBound`, `VarPtr`, `AtomicAdd`),
  UBE's own words (`Asm`, `SyncLock`, `CallNew`) and names of the library's inner procedures, which no program can know of.
- `FormNames` (a form): `Shape`, `TextBox`, `Font`, `Label` and `Frame` of the program beside the controls of those names. It
  writes `FormNames.txt`. To see: a text box with bold text, a red oval, a frame with a label.

      ubec OwnNames.ube OwnNames.com            (on Linux: -target linux, OwnNames)
      ubec FormNames.ube FormNames.exe

Expected on both systems: `OwnNames.expected` and `FormNames.expected`. What variables, constants and Enum members may not be
called: `tests/step7/NameErr.bas`.
