# Tests of the IDE

`Core.ube` is a console program that tests what the IDE is built on, without a window:

    ube tests/step11/ide/Core.ube Core.com
    Core.com .

It prints `WRONG` for each fault and ends with `N good, 0 wrong`. It checks undo and redo with 400 random changes, the speed with 20,000 lines, the
tidying of lines, the checking of single lines, and for every project and source file below the folder that opening and saving gives the same bytes. The
sources go through the tidying and the line check too; what it would change or object to is printed (mistakes on purpose in the tests).
