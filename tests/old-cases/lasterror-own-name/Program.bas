Option Explicit

Dim LastError As Long

Sub Main()
  On Error Resume Next
  Dim Z As Long
  Dim X As Long
  Console.Show
  LastError = 7
  X = (1 \ Z)
  Console.WriteLine LastError
End Sub
