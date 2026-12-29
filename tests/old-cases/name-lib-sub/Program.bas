' A Sub named Lib (0.0.178), called as a statement and with Call, as VB6 takes it.
Option Explicit

Sub Main()
  Console.Show
  Lib 5
  Call Lib(6)
End Sub

Sub Lib(ByVal N As Long)
  Console.WriteLine "lib " & N
End Sub
