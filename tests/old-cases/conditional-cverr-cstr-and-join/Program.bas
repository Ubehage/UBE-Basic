Attribute VB_Name = "Program"
Option Explicit
Sub Main()
  Console.Show
#Const E = CVErr(5)
#If CStr(E) = "Error 5" Then
  Console.WriteLine "ce T"
#End If
#If CVar(E) & "" = "" Then
#End If
  Console.WriteLine "end"
End Sub
