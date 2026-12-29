VERSION 1.0 CLASS
BEGIN
  MultiUse = -1
END
Attribute VB_Name = "Kid"
Option Explicit

Public Name As String
Public Partner As Kid
Public Held As Variant
Private Fixed(1 To 2) As Kid
Private Box As Pair
Private Others() As Kid

Private Sub Class_Initialize()
  Made = (Made + 1)
  Name = "k" & Made
End Sub

Private Sub Class_Terminate()
  Ended = (Ended + 1)
End Sub

Public Sub Keep(ByVal Kind As Long, ByVal Other As Kid)
  Select Case Kind
    Case 1
      Set Fixed(2) = Other
    Case 2
      Set Box.K = Other
    Case Else
      ReDim Preserve Others(1 To 1)
      Set Others(1) = Other
  End Select
End Sub
