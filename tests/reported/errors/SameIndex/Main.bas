' FAULT: the compiler accepts two controls a with the same Index = 1 in F1.frm. Only one of them exists: shows 1.
' Expected: a message when the program is built (or when the form is loaded, as in VB6).
Option Explicit
Sub Main()
    Load F1
    MsgBox F1.Controls.Count
    Unload F1
End Sub
