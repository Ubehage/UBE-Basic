Attribute VB_Name = "Program"
Option Explicit
Sub Main()
  Console.Show
#If CStr(CVErr(2.5)) = "Error 2" Then
  Console.WriteLine "round2 T"
#Else
  Console.WriteLine "round2 F"
#End If
#If CStr(CVErr(3.5)) = "Error 4" Then
  Console.WriteLine "round4 T"
#End If
  Console.WriteLine "end"
End Sub
