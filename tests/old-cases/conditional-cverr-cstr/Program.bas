Attribute VB_Name = "Program"
Option Explicit
Sub Main()
  Console.Show
#If CStr(CVErr(7)) = "Error 7" Then
  Console.WriteLine "cstr T"
#Else
  Console.WriteLine "cstr F"
#End If
  Console.WriteLine "end"
End Sub
