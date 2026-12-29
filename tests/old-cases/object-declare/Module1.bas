Attribute VB_Name = "Module1"
Option Explicit
Private Declare Sub Sleep Lib "kernel32" (ByVal X As Object)

Sub Main()
  Call Sleep(Nothing)
End Sub
