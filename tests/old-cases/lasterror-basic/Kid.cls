VERSION 1.0 CLASS
BEGIN
  MultiUse = -1
END
Attribute VB_Name = "Kid"
Option Explicit

'A statement of Class_Terminate fails: LastError gets it, Err is the caller's again afterwards.
Private Sub Class_Terminate()
  On Error Resume Next
  Dim Z As Long
  Z = (1 \ Z)
End Sub
