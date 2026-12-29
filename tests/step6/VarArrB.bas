Attribute VB_Name = "VarArrB"
Option Explicit
Option Base 1
' The part of VarArr that has Option Base 1.

Public Sub BaseOne()
    Dim v As Variant, a(2) As Integer
    On Error Resume Next
    W "Array: " & Show(Array(1, 2)) & Show(Array())
    ReDim v(3): W "ReDim: " & Show(v)
    v = a: W "typed: " & Show(v)
    v = Split("a b"): W "Split: " & Show(v)
    ReDim v(0): W "ReDim 0: " & Err.Number
End Sub
