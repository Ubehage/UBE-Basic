VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "ForCounter"
Option Explicit
Private mN As Long
Private mV As Variant

Public Function Sum(ByVal T As Long) As Long
    Dim k As Long
    On Error GoTo Bad
    If T = 9 Then Exit Function
    mN = 1
    For k = 1 To 3
        For mN = 0 To 9 Step 8: Sum = Sum + mN: Next
    Next
    Sum = Sum + mN + 1
    Exit Function
Bad:
    Sum = -1
End Function

' Each second round ends at the line with the error and goes on after it.
Public Function Skip() As Long
    Dim z As Long
    On Error GoTo Bad
    For mN = 1 To 6
        Skip = Skip + mN
        If mN Mod 2 = 0 Then z = z \ 0
        Skip = Skip + z
    Next
    Exit Function
Bad:
    z = 1
    Resume Next
End Function

Public Function Kinds() As Long
    Dim x As Variant
    On Error Resume Next
    For mV = 1 To 2.5
        x = 1 / (mV - 1)
    Next
    For Each mV In Array(1, 2, 3)
        x = 1 / (mV - 2)
        Kinds = mV
    Next
End Function
