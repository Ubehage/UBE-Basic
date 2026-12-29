Attribute VB_Name = "Program"
Option Explicit
Sub Main()
  Dim X As Long
  Console.Show
  X = 1 + _
#If 1 Then
  2
#End If
  Console.WriteLine CStr(X)
End Sub
