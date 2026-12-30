VERSION 1.0 CLASS
BEGIN
  MultiUse = -1
END
Attribute VB_Name = "LockBox"
Option Explicit
Public Event Told(N As String, Result As Long)
Private WithEvents mSelf As LockBox
Private c() As String

Public Function Join(N As Variant) As String
    Join = "(" & N & ")"
End Function

Public Function Fails(N As String) As String
    Err.Raise 1001
End Function

' The array is locked while the event has its element, and free after it.
Public Function Tell(N As String) As Long
    Dim r As Long
    ReDim c(0 To 3)
    Set mSelf = Me
    RaiseEvent Told(c(1), r)
    Set mSelf = Nothing
    ReDim c(0 To 5)
    Tell = r
End Function

Private Sub mSelf_Told(N As String, Result As Long)
    On Error Resume Next
    ReDim c(0 To 4)
    Result = Err.Number
End Sub
