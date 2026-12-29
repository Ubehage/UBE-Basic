VERSION 1.0 CLASS
BEGIN
  MultiUse = -1
END
Attribute VB_Name = "Kid"
Option Explicit

Public Name As String
Public Partner As Kid

Private Sub Class_Terminate()
  Ended = Ended + 1
  If ((Ended Mod 1000) = 0) Then Set Saved = Me
  If ((Ended Mod 777) = 0) Then
    Set Extra = New Kid
    Extra.Name = "extra"
    Set Extra.Partner = Extra
  End If
End Sub
