Attribute VB_Name = "Module1"
Option Explicit
Type TA
  P As Module3.TP
End Type
Sub Main()
  Dim X As TA
  Console.Show
  Console.WriteLine CStr(Len(X))
End Sub
