Attribute VB_Name = "FailedProc"
Option Explicit
' After a procedure's first error the rest of it is not made: the compiler once looped until its stack
' ran out on an array element read after an error (an array variable's slot was refused, and the
' fallback came back to the same place). A1 and A2 give their errors, and the compiler ends normally.

Private R(3) As LongLong

Private Sub A1()
    Dim ok As Boolean, i As Long
    Nope 1
    For i = 0 To 3
        If R(i) <> 2 * (50 * Len(CStr(i)) + 1000 * i) Then ok = False
    Next
End Sub

Private Sub A2()
    Dim L(3) As Long, ok As Boolean
    ok = Nope2
    ok = L(1) = 0
    L(2) = L(1) + R(0)
End Sub

Sub Main()
    Debug.Print 1
    R(1) = R(0)
End Sub
