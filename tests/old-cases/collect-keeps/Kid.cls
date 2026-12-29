VERSION 1.0 CLASS
BEGIN
  MultiUse = -1
END
Attribute VB_Name = "Kid"
Option Explicit

Public Name As String
Public Partner As Kid
Public Held As Variant

Private Sub Class_Initialize()
  Made = (Made + 1)
  Name = "k" & Made
End Sub

Private Sub Class_Terminate()
  Ended = (Ended + 1)
  Name = "ended"
End Sub

Public Function Work(ByVal Count As Long) As Boolean
  Dim Before As String
  Before = Name
  Garbage Count
  Work = ((Name = Before) And (Partner.Partner Is Me))
End Function
