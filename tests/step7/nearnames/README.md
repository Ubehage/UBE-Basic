# A name of the module itself comes before public names of other modules

`run.sh COMPILER` lets `make.pl` write a program in which every kind of name that a module has itself (Private Sub, Function, Property, Declare, variable, `PerThread`
variable, array, Const, Enum member, Type, Enum; and a local, a parameter, a Static, a local Const) stands against every kind of public name of another module
(the same kinds, and the object of a class or form). In each pair the name must be the own one: read, called, assigned, passed ByRef, as a loop variable, in a constant
expression, as an array bound. The program does it in a standard module and a class, and in a copy of std-lib in a standard module and a class of the library
(`Library=`). Expected:

    1152 checks in the program
    1152 checks in the library
    end

With `-target linux` the program is only made: run `temp/nearnames/NearNames` on Linux. `temp/nearnames/NearForm.ube` has the form `NearF` as well (1704 checks in the
program): run it where windows may be shown.

`make.pl FOLDER vb6` writes the same program for VB6, without PerThread and the library: VB6 accepts it and gives the same answers (2027-01-01).
`refused/NearErr.ube`: where the own name cannot be used as the line wants, the other module's is not taken either, as in VB6; its `.txt` has the messages (tests/messages.sh).
