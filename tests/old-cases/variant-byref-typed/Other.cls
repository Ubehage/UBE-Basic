VERSION 1.0 CLASS
BEGIN
  MultiUse = -1
END
Attribute VB_Name = "Other"
Option Explicit

Public Count As Long

Public Sub Bump(V As Variant)
  On Error Resume Next
  V = V + 10
End Sub

Public Property Let Value(NewValue As Variant)
  On Error Resume Next
  NewValue = NewValue + 100
End Property
