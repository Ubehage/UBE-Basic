Attribute VB_Name = "Module1"
Option Explicit
Private Declare Sub Sleep Lib "kernel32" (ByVal X As Class1)


Sub Main()
  Dim X As Class1
  Call Sleep(X)
End Sub
