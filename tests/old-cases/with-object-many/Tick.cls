VERSION 1.0 CLASS
BEGIN
  MultiUse = -1
END
Attribute VB_Name = "Tick"
Option Explicit

Public Text As String

Private Sub Class_Initialize()
  Made = (Made + 1)
  Text = "t" & Made
End Sub

Private Sub Class_Terminate()
  Ended = (Ended + 1)
End Sub

Public Function Size() As Long
  Size = Len(Text)
End Function
