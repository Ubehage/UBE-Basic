Attribute VB_Name = "FixStrGen"
Option Explicit
' Fixed-length string errors found when the code is made.

Private Type Rec
    F As String * 4
End Type

Declare Sub TakeRec Lib "kernel32" (R As Rec)
Declare Sub TakeStr Lib "kernel32" (S As String)

Sub Main()
End Sub

Sub NotLong()
    Dim f As String * 4
    TakeLong f
End Sub

Sub TakeLong(N As Long)
End Sub

' No error: a Declare takes both.
Sub ToDeclare()
    Dim f As String * 4
    TakeStr f
End Sub

Sub RecToDeclare()
    Dim r As Rec
    TakeRec r
End Sub

