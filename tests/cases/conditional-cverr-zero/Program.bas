Attribute VB_Name = "Program"
Option Explicit
Sub Main()
  Console.Show
#If CStr(CVErr(0)) = "Error 0" Then
  Console.WriteLine "zero T"
#End If
  Console.WriteLine "end"
End Sub
