Attribute VB_Name = "Program"
Option Explicit
#Const A = 1
Sub Main()
  Dim A As Long
  A = 5
  Console.Show
  Console.WriteLine CStr(A)
#If A = 1 Then
  Console.WriteLine "A still 1"
#End If
End Sub
