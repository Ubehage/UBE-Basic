VERSION 1.0 CLASS
BEGIN
  MultiUse = -1
END
Attribute VB_Name = "CI"
Option Explicit
Private Sub Class_Initialize()
  Dim Y As Byte
  InitCount = InitCount + 1
  Trace "Init1 #" & InitCount
  Y = 200
  If (InitCount = 1) Then Y = Y + Y
  Trace "Init2 #" & InitCount
End Sub
Private Sub Class_Terminate()
  TermCount = TermCount + 1
  Trace "Term #" & TermCount
End Sub
