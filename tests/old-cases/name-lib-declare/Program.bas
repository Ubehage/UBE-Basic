' A declared Function named Lib (Declare Function Lib Lib ...; 0.0.178), as VB6 takes it.
Option Explicit

Private Declare Function Lib Lib "kernel32" Alias "GetTickCount" () As Long

Sub Main()
  Console.Show
  Console.WriteLine "1 " & (Lib() <> 0)
End Sub
