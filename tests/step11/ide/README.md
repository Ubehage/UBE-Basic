# Tests of the IDE

`Core.ube` is a console program that tests what the IDE is built on, without a window:

    ube tests/step11/ide/Core.ube Core.com
    Core.com .

It prints `WRONG` for each fault and ends with `N good, 0 wrong`. It checks undo and redo with 400 random changes, the speed with 20,000 lines, the
tidying of lines, the checking of single lines, and for every project and source file below the folder that opening and saving gives the same bytes. The
sources go through the tidying and the line check too; what it would change or object to is printed (mistakes on purpose in the tests).

`Definitions.ube` is a console program that asks for the definitions of names in `demo/` and in std-lib (run it from the repository's root):

    ube tests/step11/ide/Definitions.ube Definitions.com

`Drive.ube` makes a small program that works the IDE with the mouse and keys, for the tests in the virtual machines. It reads lines such as `click 100 200`,
`type Dim a As Long`, `key C-S-F8`, `move X Y`, `drag X1 Y1 X2 Y2`, `wheel X Y -3`, `wait 500`. `demo/` is the project that the tests open.
